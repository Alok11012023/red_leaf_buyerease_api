Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Collections.Generic

Namespace BuyerEaseBH
    Partial Class UserControl_HTMLReport
        Inherits System.Web.UI.UserControl
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Private _IDsToQuery As String
        Private _captionName As String
        Private _refreshable As Boolean
        Private _loadWhat As String
        Private int00ForceReload As Integer
        Public Property IDsToQuery() As String
            Get
                Return _IDsToQuery
            End Get
            Set(ByVal value As String)
                _IDsToQuery = value
            End Set
        End Property

        Public Property CaptionName As String
            Get
                Return _captionName
            End Get
            Set(ByVal value As String)
                _captionName = value
            End Set
        End Property

        Public Property Refreshable As Boolean
            Get
                Return _refreshable
            End Get
            Set(ByVal value As Boolean)
                _refreshable = value
            End Set
        End Property

        Public Property LoadWhat As String
            Get
                Return _loadWhat
            End Get
            Set(ByVal value As String)
                _loadWhat = value
            End Set
        End Property

        Private _Height As Integer
        Public Property Height() As Integer
            Get
                Return _Height
            End Get
            Set(ByVal value As Integer)
                _Height = value
            End Set
        End Property
        Private _Width As Integer
        Public Property Width() As Integer
            Get
                Return _Width
            End Get
            Set(ByVal value As Integer)
                _Width = value
            End Set
        End Property




        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If LoadWhat = "ATTENTIONS" Then
                spanContent.InnerHtml = LoadAttentions()
            ElseIf LoadWhat = "MISItems" Then
                spanContent.InnerHtml = LoadMISItems()
            Else
                spanContent.InnerHtml = LoadAlerts()
            End If
            PnlControlID.Height = Height
            pnlControl.Height = Height
            PnlControlID.Width = Width
            pnlControl.Width = (Width * 98) / 100
            lblCaption.Text = CaptionName
            PnlControlID.Expanded = True
            PnlControlID.DisplayVisible = True
            PnlControlID.ContentPanel.Direction = ContentDirection.LeftToRight


        End Sub

        Private Function LoadAttentions() As String
            LoadAttentions = GetHeader()
            LoadAttentions = LoadAttentions & " <TR><TD>" & GetAttentionData() & "</TD></TR>"

            LoadAttentions = LoadAttentions & "<tr><td colspan='6' class=' FourPX'>&nbsp;</td></tr></table>"
        End Function

        Private Function LoadAlerts() As String
            LoadAlerts = GetHeader()
            LoadAlerts = LoadAlerts & " <TR><TD>" & GetAlertsData() & "</TD></TR>"

            LoadAlerts = LoadAlerts & "<tr><td colspan='6' class=' FourPX'>&nbsp;</td></tr></table>"
        End Function

        Private Function LoadMISItems() As String
            LoadMISItems = GetHeader()
            LoadMISItems = LoadMISItems & " <TR><TD>" & GetMISItemMst() & "</TD></TR>"
            LoadMISItems = LoadMISItems & "<tr><td colspan='6' class=' FourPX'>&nbsp;</td></tr></table>"
        End Function

        Private Function GetHeader() As String
            GetHeader = ""

            Dim intHideCol As Int16

            intHideCol = 0 + 0 + 1 + 0
            ' == Put Table Title ======================================================================================
            GetHeader = "<table name='exHdr" & PnlControlID.ID.ToString() & "' id='exHdr" & PnlControlID.ID.ToString() & "' " _
                & " style='display: ' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>"

            'GetHeader = GetHeader & "<tr height='20'>"

            '' Collapse / Expand

            'GetHeader = GetHeader & "<td nowrap width='" & (95 + intHideCol) & "%' colspan='" & (1 + intHideCol) & "' " _
            '    & " align='left' valign='middle' class=''>"
            'GetHeader = GetHeader & "<input type='hidden' name='hdLoaded" & PnlControlID.ID.ToString() & "' id='hdLoaded" & PnlControlID.ID.ToString() & "' value='0' />"
            'GetHeader = GetHeader & "&nbsp;<a class='AncHomePage' style='color: white' href='javascript:ShowCSTree(" & Chr(34) & PnlControlID.ID.ToString() & Chr(34) & ")'>"
            'GetHeader = GetHeader & CaptionName & "</a>&nbsp;</td>"
            btnRefresh.Visible = Refreshable
            btnRefresh.ImageUrl = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/refresh.gif"
            ' Refresh - via Image
            'If Refreshable Then
            '    GetHeader = GetHeader & "<td nowrap id='ex" & PnlControlID.ID.ToString() & "' name='ex" & PnlControlID.ID.ToString() & "' " _
            '        & " style='' " _
            '        & " nowrap width='1%' align='left' valign='middle' class='BorderLeftWhite'>"
            '    GetHeader = GetHeader & "<img style='cursor: pointer; margin-top: 1px; margin-bottom: 2px; margin-left: 2px; margin-right: 2px;' " & _
            '            " onclick='LoadCS(" & Chr(34) & "" & PnlControlID.ID.ToString() & "" & Chr(34) & ",1)' " & _
            '            " alt='Refresh' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/refresh.gif' />"
            '    GetHeader = GetHeader & "</td>"
            'End If
            'GetHeader = GetHeader & "</tr>"
            ' =========================================================================================================

            ' --- Put Legends --------------------------------------------
            If LoadWhat = "ALERTS" Then
                GetHeader = GetHeader & "<tr id='ex" & PnlControlID.ID.ToString() & "' name='ex" & PnlControlID.ID.ToString() & "' " _
                    & " style='display: '>" & vbNewLine
                GetHeader = GetHeader & "<td nowrap class='' colspan='6' align=center valign=top>"
                GetHeader = GetHeader & "	    <span style='width:'40px height: 20px' class='bg2 BorderBlackLeft BorderBlackRight BorderBlackTop BorderBlackBottom NinePX'>&nbsp;&nbsp;</span>"
                GetHeader = GetHeader & "	    <span class='NinePX'>Exceptions&nbsp;&nbsp;</span>"
                GetHeader = GetHeader & "	    <span style='width:'40px height: 40px' class='bg1 BorderBlackLeft BorderBlackRight BorderBlackTop BorderBlackBottom NinePX'>&nbsp;&nbsp;</span>"
                GetHeader = GetHeader & "	    <span class='NinePX'>Recently Done</span>"
                GetHeader = GetHeader & "</td></tr>"
                GetHeader = GetHeader & "<tr id='ex" & PnlControlID.ID.ToString() & "' name='ex" & PnlControlID.ID.ToString() & "' " _
                    & " style='display: '>"
                GetHeader = GetHeader & "<td colspan='6' class=' FourPX'>&nbsp;</td></tr>"
            End If
            ' ------------------------------------------------------------


        End Function

        Private Function GetAttentionData() As String
            Dim intLoop As Integer
            Dim strDisplayString, strQuery, strValue As String
            Dim ds As DataSet

            ' --- Re-calculate Counts ------------------------------------
            If int00ForceReload = 1 Then
                CommonFxn.ExecuteSP("DA_LoadUsers", "@RecProcUserID", "" & CommonFxn.User.ID & "")
            End If
            ' ------------------------------------------------------------

            ' --- Load Attention Count -----------------------------------
            strQuery = " Select sys.ContentID, ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) As ShowNoShow, " & _
                " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sys.SeqNo)) As SeqNo, sys.ContentType, " & _
                " atVal.UserID, atVal.Icon, atVal.Html, atVal.AttnValues, atVal.Message, atVal.URL, atVal.Image, " & _
                " DateDiff(d, DateAdd(ss," & CommonFxn.User.TimeDiff & ",atVal.recDt), getdate() ) recDayDiff, atVal.recDt " & _
                " From sysFormConfig sys " & _
                " Inner Join userRight ua on ua.OptionID = sys.OptionID And ua.UserID = '" & CommonFxn.User.ID & "' " & _
                " Inner Join OptionTable opt on opt.OptionID = sys.OptionID " & _
                " Left Join userFormConfig DefUr on DefUr.FormID = sys.FormID And DefUr.ContentID = sys.ContentID And DefUr.pUserID is null " & _
                " Left Join userFormConfig ur on ur.FormID = sys.FormID And ur.ContentID = sys.ContentID And ur.pUserID = '" & CommonFxn.User.ID & "' " & _
                " Inner Join DashboardAttention atVal on atVal.FormID = sys.FormID And atVal.ContentID = sys.ContentID " & _
                " 			And ( (sys.ContentType = 0 And ISNULL(atVal.UserID,'') = '" & CommonFxn.User.ID & "') " & _
                " 					Or (sys.ContentType = 1 And atVal.UserID is null) ) " & _
                " Where sys.FormID = 'DASHBOARDATTENTION'  and atVal.AttnValues > 0 AND sys.ContentID IN (" & IDsToQuery & ")  " & _
                "       /* And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " */ " & _
                "       /* And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 */ " & _
                " Order by SeqNo, sys.ContentID "
            ds = CommonFxn.GetData(strQuery)

            If IsNothing(ds) Then Return "-- None --"
            If ds.Tables(0).Rows.Count < 1 Then Return "-- None --"
            ' ------------------------------------------------------------

            ' === Format Count ==============================================================================
            strDisplayString = "<table width='100%' border='0' cellpadding='2' cellspacing='0'>" & vbNewLine

            ' --- Display Password Expiry --------------------------------
            '' strDisplayString &= GetPasswordExpiry()
            ' ------------------------------------------------------------

            ' --- Display Attention Count --------------------------------
            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                'If ds.Tables(0).Rows(intLoop).Item("ShowNoShow") > 1 Or ds.Tables(0).Rows(intLoop).Item("AttnValues") > 0 Then
                If ds.Tables(0).Rows(intLoop).Item("recDayDiff") > 0 Then
                    strValue = Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "d-MMM")
                Else
                    strValue = Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "h:mm tt")
                End If

                strDisplayString &= "<tr title='As of: " & strValue & "'>" & vbNewLine
                strDisplayString &= "<td width='1%' valign='top' align='right' class='BorderTop'>" & vbNewLine
                If Trim(ds.Tables(0).Rows(intLoop).Item("Image")) <> "" Then
                    strDisplayString &= "<img src='" & Replace(Trim(ds.Tables(0).Rows(intLoop).Item("Image")), "@@PATH@@", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)) & "'></img>" & vbNewLine
                ElseIf Val(ds.Tables(0).Rows(intLoop).Item("Icon")) > 0 Then
                    strDisplayString &= "<span style='Font-Family: Wingdings; Font-Size: x-small; color:'>" & Chr(Asc(Trim(ds.Tables(0).Rows(intLoop).Item("Icon")))) & "</span>" & vbNewLine
                Else
                    strDisplayString &= "&nbsp;" & vbNewLine
                End If
                strDisplayString &= "</td>" & vbNewLine

                strDisplayString &= "<td width='99%' valign='top' align='left' class='BorderTop'>" & vbNewLine
                strDisplayString &= "" & Replace(Trim(ds.Tables(0).Rows(intLoop).Item("HTML")), "@@PATH@@", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)) & "" & vbNewLine
                strDisplayString &= "</td></tr>" & vbNewLine
                'End If
            Next
            ' ------------------------------------------------------------

            strDisplayString &= "</table>" & vbNewLine
            ' ===============================================================================================

            Return strDisplayString
        End Function

        Sub Refresh_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
            int00ForceReload = 1
            If LoadWhat = "ATTENTIONS" Then
                spanContent.InnerHtml = LoadAttentions()
            ElseIf LoadWhat = "MISItems" Then
                spanContent.InnerHtml = LoadMISItems()
            Else
                spanContent.InnerHtml = LoadAlerts()
            End If
        End Sub

        Private Function GetAlertsData() As String
            Dim intRowLoop, intColLoop, intColCount As Integer
            Dim intActivityCount, intCellValue, intExceptionRowTotal, intExceptionTotals(8) As Integer
            Dim strDisplayString, strActivityTypeID, strActivityID, strActivityDescr, _
                    strSubActMainID, strSubActivityID, strActivityDs, strSubActivityDs, strColumnVisibility, strAnchorString, strQry, strSysQry As String
            Dim ds As DataSet
            Dim dtTnA, dtFormConfig As DataTable
            Dim dRow() As DataRow
            Dim RepFxn As New ReportFxn(CommonFxn)
            Dim intExShowNoShow2 As FrontCommon.FormContentShow

            ' == Load Data ============================================================================================
            If Val(IDsToQuery) < 50 Then
                strQry = RepFxn.BuildExceptionsQuery(IDsToQuery)

                'strQry = " Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, " & _
                '    " gdActivity.MainDescr As ActivityDescr, tbl.ExceptionType, Count(*) As ExceptionCount " & _
                '    " From (" & strQry & ") tbl " & _
                '    " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
                '    " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID " & _
                '    " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, gdActivity.MainDescr, tbl.ExceptionType " & _
                '    " Order by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, gdActivity.MainDescr, tbl.ExceptionType "
                strQry = " Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
                    " ActivityDescr = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
                    " gdActivity.MainDescr As ActivityDs, ISNULL(gdSubAct.SubDescr,'') As SubActivityDs, " & _
                    " ISNULL(gdSubAct.MainID,'') As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount " & _
                    " From (" & strQry & ") tbl " & _
                    " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
                    " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID And ISNULL(sys.ActivityHCID,'') = ISNULL(tbl.SubActivityID,'') " & _
                    " Left join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = tbl.SubActivityID " & _
                    " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, gdActivity.MainDescr, ISNULL(gdSubAct.SubDescr,''), " & _
                    "       sys.SeqNo, tbl.ActivityID, tbl.SubActivityID, ISNULL(gdSubAct.MainID,''), tbl.ExceptionType, " & _
                    "       lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End) " & _
                    " Order by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, ActivityDescr, tbl.ExceptionType  "
            Else
                strSysQry = RepFxn.BuildSysExceptionsQuery(IDsToQuery)
                strQry = " Select  tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
                " sysA.MainDescr ActivityDescr , " & _
                " sysA.MainDescr As ActivityDs, ISNULL(sysA.Abbrv,'') As SubActivityDs, " & _
                " '' As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount  " & _
                "  from (" & strSysQry & ") tbl Inner Join sysAlertActivity sysA on lTRim(Rtrim(sysA.mainID))=lTRim(Rtrim(tbl.ActivityiD)) " & _
                " Group By tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,''), " & _
                " sysA.MainDescr , sysA.MainDescr, ISNULL(sysA.Abbrv,''),  tbl.ExceptionType "


            End If
            
               
            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) Then Return "-- None --"
            dtTnA = ds.Tables(0)
            If dtTnA.Rows.Count < 1 Then Return "-- None --"
            dtFormConfig = FrontObject.GetFormConfig("BUYEREASEDASHBOARD")
            ' =========================================================================================================

            ' == Display Data =========================================================================================
            strDisplayString = ""
            While intRowLoop < dtTnA.Rows.Count
                strActivityTypeID = dtTnA.Rows(intRowLoop).Item("ActivityTypeID")
                intExShowNoShow2 = FrontObject.GetFormConfig(dtFormConfig, "AlertNException" & strActivityTypeID)
                intActivityCount = 0

                ' --- Build Column Visibilility Logic ------------------------
                strColumnVisibility = GetColumnVisibility(dtTnA, strActivityTypeID)
                intColCount = Len(Trim(Replace(strColumnVisibility, "0", "")))
                ' ------------------------------------------------------------

                'strDisplayString &= "<tr id='exAlertNException' name='exAlertNException' " _
                '    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>" & vbNewLine
                'strDisplayString &= "<td colspan='6' align='center' valign='top' class='GroupBorderLeft  GroupBorderRight'>" & vbNewLine
                strDisplayString &= "<table width='100%' border='0' cellpadding='2' cellspacing='0'>" & vbNewLine

                ' --- Put Column Heading -------------------------------------
                strDisplayString &= "<tr>" & vbNewLine
                strDisplayString &= "<td nowrap width='1%' align='left' valign='middle' class=' silver'>" & vbNewLine
                'strDisplayString &= "<img style='cursor: pointer' " & _
                '        " onclick='ShowTree(" & Chr(34) & "AlertNException" & strActivityTypeID & "" & Chr(34) & ")' " & _
                '        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                '                & "/sysImages/" & IIf(intExShowNoShow2 = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                '        " name='exImgAlertNException" & strActivityTypeID & "' id='exImgAlertNException" & strActivityTypeID & "' />" & vbNewLine
                strDisplayString &= "</td>" & vbNewLine
                strDisplayString &= "<td align='left' valign='middle' class=' BorderRight silver questions Bold'>" & vbNewLine
                ''strDisplayString &= "<a class='questions Bold' href='javascript:ShowTree(" & Chr(34) & "AlertNException" & strActivityTypeID & Chr(34) & ")'>" & vbNewLine
                strDisplayString &= "<span class='XXSmall'>" & dtTnA.Rows(intRowLoop).Item("ActivityTypeDescr") & "</span>" & vbNewLine
                If strActivityTypeID = "045" Then
                    strDisplayString &= "<br /><span class='NinePX'>" & IIf(CommonFxn.User.UserPreferences.Item("AlertLevel") = 0, "PO+SKU level<br />[Order-line]", "[PO level]") & "</span>" & vbNewLine
                End If
                strDisplayString &= "</td>" & vbNewLine
                For intColLoop = 0 To 8
                    intExceptionTotals(intColLoop) = 0
                    If Val(Mid(strColumnVisibility, intColLoop + 1, 1)) > 0 Then
                        strDisplayString &= "<td id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: ' " _
                            & " style='width: 1%' align='right' valign='bottom' " _
                            & " class=' BorderRight questions Bold XXSmall " & IIf(intColLoop < 4 Or intColLoop = 7, "bg2", "bg1") & "'>" & vbNewLine
                        If strActivityTypeID = "048" Then
                            strDisplayString &= "&nbsp;" & vbNewLine
                        Else
                            strDisplayString &= "<img src='sysImages/AlertColHd" & IIf(intColLoop = 8, 1, IIf(intColLoop = 7, 0, IIf(intColLoop > 3, intColLoop - 3, intColLoop))) & ".gif'>" & vbNewLine
                        End If
                        strDisplayString &= "</td>" & vbNewLine
                    End If
                Next
                If intColCount > 1 Then
                    strDisplayString &= "<td id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: ' " _
                            & " style='width: 1%' align='right' valign='bottom' class=' BorderLeftWhite silver questions Bold XXSmall SmallCaps'>" & vbNewLine
                    strDisplayString &= "<img src='sysImages/AlertColHd9.gif'>" & vbNewLine
                    strDisplayString &= "</td>" & vbNewLine
                End If
                strDisplayString &= "</tr>" & vbNewLine
                ' ------------------------------------------------------------

                Do While intRowLoop < dtTnA.Rows.Count
                    If strActivityTypeID <> dtTnA.Rows(intRowLoop).Item("ActivityTypeID") Then Exit Do

                    strActivityID = dtTnA.Rows(intRowLoop).Item("ActivityID")
                    strActivityDescr = dtTnA.Rows(intRowLoop).Item("ActivityDescr")

                    strActivityDs = dtTnA.Rows(intRowLoop).Item("ActivityDs")
                    strSubActMainID = dtTnA.Rows(intRowLoop).Item("SubActMainID")
                    strSubActivityID = dtTnA.Rows(intRowLoop).Item("SubActivityID")
                    strSubActivityDs = dtTnA.Rows(intRowLoop).Item("SubActivityDs")
                    intActivityCount += 1 : intExceptionRowTotal = 0

                    ' --- Put Row ------------------------------------------------
                    strDisplayString &= "<tr id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: '>" & vbNewLine
                    strDisplayString &= "<td colspan='2' align='left' valign='middle' class='BorderRight BorderTop questions'>" & vbNewLine
                    strDisplayString &= dtTnA.Rows(intRowLoop).Item("ActivityDescr") & vbNewLine
                    strDisplayString &= "</td>" & vbNewLine
                    For intColLoop = 0 To 8
                        If Val(Mid(strColumnVisibility, intColLoop + 1, 1)) > 0 Then
                            dRow = dtTnA.Select("ActivityTypeID = '" & strActivityTypeID & "' " & _
                                    " And ActivityID = '" & strActivityID & "' " & _
                                    " And SubActivityID = '" & strSubActivityID & "' " & _
                                    " And ExceptionType = " & intColLoop & " ")
                            intCellValue = 0
                            If dRow.Length > 0 Then intCellValue = dRow(0).Item("ExceptionCount")
                            intExceptionRowTotal += intCellValue
                            intExceptionTotals(intColLoop) += intCellValue

                            strDisplayString &= "<td style='width: 1%' align='right' valign='bottom' class='BorderRight BorderTop " & IIf(intColLoop < 4 Or intColLoop = 7, "bg2", "bg1") & "'>" & vbNewLine
                            strAnchorString = ""
                            If intCellValue > 0 Then
                                strAnchorString = "href='javascript:OpenException(" _
                                    & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                    & Chr(34) & Trim(strActivityID) & Chr(34) & ", " _
                                    & Chr(34) & Replace(strActivityDs, "'", "") & Chr(34) & ", " _
                                    & Chr(34) & strSubActMainID & Chr(34) & ", " _
                                    & Chr(34) & strSubActivityID & Chr(34) & ", " _
                                    & Chr(34) & Replace(strSubActivityDs, "'", "") & Chr(34) & ", " _
                                    & Format(intColLoop, "0") & ")'"
                            End If
                            strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                            strDisplayString &= Format(intCellValue, "0") & vbNewLine
                            strDisplayString &= "</a></td>" & vbNewLine
                        End If
                    Next
                    If intColCount > 1 Then
                        strDisplayString &= "<td style='width: 1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite silver questions Bold XXSmall'>" & vbNewLine
                        strAnchorString = ""
                        If intExceptionRowTotal > 0 Then
                            strAnchorString = "href='javascript:OpenException(" _
                                & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                & Chr(34) & strActivityID & Chr(34) & ", " _
                                & Chr(34) & Replace(strActivityDescr, "'", "") & Chr(34) & ", " _
                                & Chr(34) & strSubActMainID & Chr(34) & ", " _
                                & Chr(34) & strSubActivityID & Chr(34) & ", " _
                                & Chr(34) & Replace(strSubActivityDs, "'", "") & Chr(34) & ", " _
                                & "9" & ")'"
                        End If
                        strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                        strDisplayString &= Format(intExceptionRowTotal, "0") & vbNewLine
                        strDisplayString &= "</a></td>" & vbNewLine
                    End If
                    strDisplayString &= "</tr>" & vbNewLine
                    ' ------------------------------------------------------------

                    Do While intRowLoop < dtTnA.Rows.Count
                        If strActivityTypeID <> dtTnA.Rows(intRowLoop).Item("ActivityTypeID") _
                                Or strActivityID <> dtTnA.Rows(intRowLoop).Item("ActivityID") _
                                Or strSubActivityID <> dtTnA.Rows(intRowLoop).Item("SubActivityID") Then Exit Do
                        intRowLoop += 1
                    Loop
                Loop

                ' --- Put Total ----------------------------------------------
                If intActivityCount > 1 Then
                    strDisplayString &= "<tr id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: '>" & vbNewLine
                    strDisplayString &= "<td colspan='2' align='left' valign='middle' class='BorderRight BorderTop questions Bold XXSmall'>" & vbNewLine
                    strDisplayString &= "Total: " & vbNewLine
                    strDisplayString &= "</td>" & vbNewLine
                    intExceptionRowTotal = 0
                    For intColLoop = 0 To 8
                        If Val(Mid(strColumnVisibility, intColLoop + 1, 1)) > 0 Then
                            intExceptionRowTotal += intExceptionTotals(intColLoop)

                            strDisplayString &= "<td style='width: 1%' align='right' valign='bottom' class='BorderRight BorderTop questions Bold XXSmall " & IIf(intColLoop < 4 Or intColLoop = 7, "bg2", "bg1") & "'>" & vbNewLine
                            strAnchorString = ""
                            If intExceptionTotals(intColLoop) > 0 Then
                                strAnchorString = "href='javascript:OpenException(" _
                                    & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Format(intColLoop, "0") & ")'"
                            End If
                            strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                            strDisplayString &= Format(intExceptionTotals(intColLoop), "0") & vbNewLine
                            strDisplayString &= "</a></td>" & vbNewLine
                        End If
                    Next
                    If intColCount > 1 Then
                        strDisplayString &= "<td style='width: 1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite silver questions Bold XXSmall'>" & vbNewLine
                        strAnchorString = ""
                        If intExceptionRowTotal > 0 Then
                            strAnchorString = "href='javascript:OpenException(" _
                                & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & "9" & ")'"
                        End If
                        strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                        strDisplayString &= Format(intExceptionRowTotal, "0") & vbNewLine
                        strDisplayString &= "</a></td>" & vbNewLine
                    End If
                    strDisplayString &= "</tr>" & vbNewLine
                End If
                ' ------------------------------------------------------------
                'strDisplayString &= "<tr><td colspan='9' class='FourPX'>&nbsp;</td></tr>")
                strDisplayString &= "</table>" & vbNewLine
                ' strDisplayString &= "</td></tr>" & vbNewLine
            End While
            ' =========================================================================================================

            Return strDisplayString
        End Function

        Private Function GetMISItemMst() As String
            Dim intLoop, intColLoop, intColCount, intCount As Integer
            Dim strDisplayString, strQuery, strView, strQryCol, strQryTotal, strGroupBy, strValue, strParam1, strParam2 As String
            Dim strOrderBy, strReportType, strCol, strAnchorString, strClass, strHDID, strSetText, strColumns() As String
            Dim ds, dsTemp As DataSet
            Dim dateTemp, dateFrom, DateTo As DateTime

            strReportType = Trim(IDsToQuery)

            strDisplayString = "" : strQuery = "" : strGroupBy = "" : strOrderBy = "" : strQryCol = "" : strQryTotal = "" : intColCount = 0

            Select Case (strReportType)
                Case "ProductWise"
                    strColumns = New String() {"Category", "Sub Category Count", "Product Count", "Item Count"}
                    strQryTotal = "count(Distinct a.Sub_CategoryID) as Ds2,count(Distinct a.ProductID) as Ds3,count(Distinct a.ItemID) as Ds4 "
                    strQryCol = "a.CategoryID as hdID,a.Category as Ds1, " + strQryTotal
                    strGroupBy = "a.CategoryID,a.Category"
                    strOrderBy = " Ds4 desc "
                    intColCount = 4

                Case "StatusWise"
                    strColumns = New String() {" Status", "Category Count", "Sub Category Count", "Product Count", "Item Count"}
                    strQryTotal = "count(Distinct a.CategoryID) as Ds2,count(Distinct a.Sub_CategoryID) as Ds3,count(Distinct a.ProductID) as Ds4,count(Distinct a.ItemID) as Ds5 "
                    strOrderBy = " Ds5 desc "
                    intColCount = 5

                Case "CollectionWise"
                    strColumns = New String() {"Collection", "Category Count", "Sub Category Count", "Product Count", "Item Count"}
                    strQryTotal = "count(Distinct a.CategoryID) as Ds2,count(Distinct a.Sub_CategoryID) as Ds3,count(Distinct a.ProductID) as Ds4,count(Distinct  a.ItemID) as Ds5 "
                    strQryCol = " a.CollectionID as hdID, ' - '+ a.Collection as Ds1, " + strQryTotal
                    strGroupBy = "a.CollectionID,a.Collection"
                    intColCount = 5

                Case Else
                    strQryTotal = ""
                    strQryCol = ""

            End Select

            If (Trim(strQryTotal) = "") Then Return "-- None --"

            strView = "" : strQuery = ""

            ' --- Load Count -----------------------------------
            strView = " Select Itm.pRowID As ItemID, ISNULL(GenC.pGenRowID,'') As CategoryID,ISNULL(GenC.MainDescr,'') As Category,  " & _
                    " ISNULL(GenSC.pGenRowID,'') As Sub_CategoryID,ISNULL(GenSC.MainDescr,'') As Sub_Category, " & _
                    " ISNULL(GenP.pGenRowID ,'') As ProductID, ISNULL(Genp.MainDescr,'') As Product, " & _
                    " Isnull(ItemShow,0) as ItemShow,ISNULL(Sampleavlble,'') as Sampleavlble,ISNULL(Artworkavlble,'') as Artworkavlble, " & _
                    " Isnull(ItemColl.CollectionID,'') as CollectionID,Isnull(gdColl.MainDescr,'') as Collection " & _
                    " From ItemMst Itm  Inner Join GenMst GenP On GenP.pGenRowID = Itm.ProdID And GenP.GenID = '035'  " & _
                    " Inner Join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID = '020'  " & _
                    " Inner Join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID = '015' " & _
                    " Left Join ItemCollection ItemColl on Itm.pRowID=ItemColl.ItemID " & _
                    " Left Join GenMst gdColl On gdColl.pGenRowID = ItemColl.CollectionID  "

            If strReportType = "ProductWise" Then
                strQuery = " Select " & strQryCol & " from ( " & strView & " ) a "
                If (Trim(strGroupBy) <> "") Then strQuery &= " Group by " & strGroupBy & " "
                If (Trim(strOrderBy) <> "") Then strQuery &= " Order by " & strOrderBy & " "

            ElseIf strReportType = "CollectionWise" Then
                strQuery = "Select t.hdID,t.Ds1,t.Ds2,t.Ds3,t.Ds4,t.Ds5,t.ItemShow from ( "
                strQuery &= " Select 'ZZZ9999' as hdID, 'Public' as Ds1, " & strQryTotal & " ,'1' as SQN, '2' as ItemShow "
                strQuery &= " from ( " & strView & " ) a where a.ItemShow = 2  Union "
                strQuery &= " Select " & strQryCol & " , '2' as SQN, '2' as ItemShow  from ( " & strView & " ) a "
                strQuery &= " where a.ItemShow = 2 "
                If (Trim(strGroupBy) <> "") Then strQuery &= " Group by " & strGroupBy & " "
                If (Trim(strOrderBy) <> "") Then strQuery &= " Order by " & strOrderBy & " "

                strQuery &= " Union Select 'ZZZ9999' as hdID, 'Private' as Ds1," & strQryTotal & ", '3' as SQN, '1' as ItemShow "
                strQuery &= " from ( " & strView & " ) a where a.ItemShow = 1 Union "
                strQuery &= " Select " & strQryCol & " , '4' as SQN, '1' as ItemShow from ( " & strView & " ) a "
                strQuery &= " where a.ItemShow = 1 "
                If (Trim(strGroupBy) <> "") Then strQuery &= " Group by " & strGroupBy & " "
                If (Trim(strOrderBy) <> "") Then strQuery &= " Order by " & strOrderBy & " "

                strQuery &= " Union Select 'ZZZ9999' as hdID, 'Hidden' as Ds1," & strQryTotal & ", '5' as SQN, '0' as ItemShow "
                strQuery &= " from ( " & strView & " ) a where a.ItemShow = 0"
                strQuery &= " ) t order by SQN "

            ElseIf strReportType = "StatusWise" Then
                strQuery = "Select t.hdID,t.Ds1,t.Ds2,t.Ds3,t.Ds4,t.Ds5,t.FromDate,t.ToDate from ( "
                strQuery &= " Select 'ART' as hdID, 'Artwork Available' as Ds1, " & strQryTotal & " ,'1' as SQN, '' as FromDate,'' as ToDate "
                strQuery &= " from ( " & strView & " ) a where a.Artworkavlble <>''  Union "
                strQuery &= " Select 'SAM' as hdID, 'Sample Available' as Ds1, " & strQryTotal & " ,'2' as SQN, '' as FromDate,'' as ToDate "
                strQuery &= " from ( " & strView & " ) a where a.Sampleavlble <>'' "

                For intLoop = 0 To 4
                    dateTemp = DateAdd(DateInterval.Year, -intLoop, DateAdd(DateInterval.Day, -1, DateTime.Now))
                    strValue = "Select Top 1 YearName, FromDate, ToDate	From FinancialYear " & _
                        " Where '" & dateTemp.ToString("dd/MMM/yyyy") & "' Between FromDate And DateAdd(ss, -1, DateAdd(d, 1, ToDate)) "
                    dsTemp = CommonFxn.GetData(strValue)
                    If Not IsNothing(dsTemp) AndAlso dsTemp.Tables(0).Rows.Count > 0 Then
                        dateFrom = CType(dsTemp.Tables(0).Rows(0)("FromDate"), DateTime)
                        DateTo = CType(dsTemp.Tables(0).Rows(0)("Todate"), DateTime)
                    Else
                        dateFrom = DateTime.Now
                        DateTo = DateAdd(DateInterval.Year, 1, DateTime.Now)
                    End If

                    strValue = "Order Shipped"
                    If intLoop = 0 Then
                        strValue &= " Since " + dateFrom.ToString("MMM-yy")
                    ElseIf (intLoop = 4) Then
                        strValue &= " Before " + DateTo.ToString("MMM-yy")
                    Else
                        strValue &= " During " + dateFrom.ToString("MMM-yy")
                        strValue &= " To " + DateTo.ToString("MMM-yy")
                    End If
                    strQuery &= " Union "
                    strQuery &= " Select 'ORD' as hdID, '" & strValue & "' as Ds1, " & strQryTotal & " ,'" & intLoop + 3 & "' as SQN, "
                    strQuery &= " '" & IIf(intLoop <> 4, dateFrom.ToString("dd/MM/yyyy"), "01/01/1995") & "' as FromDate, '" & IIf(intLoop <> 0, DateTo.ToString("dd/MM/yyyy"), "" & DateTime.Now.ToString("dd/MM/yyyy") & "") & "' as ToDate "
                    strQuery &= " from ( " & strView & " ) a where a.ItemID in "
                    strQuery &= " (Select POItemDtl.ItemID From POItemDtl Inner join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID "
                    strQuery &= " Inner join POHdr on POHdr.pRowID = POItemHdr.POID Where POItemDtl.ItemID = a.ItemID  "
                    If (intLoop <> 4) Then
                        strQuery &= " And ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) >= '" & dateFrom.ToString("dd/MMM/yyyy") & "' "
                        strQuery &= " And DateAdd(d, -1, ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))) < '" & DateTo.ToString("dd/MMM/yyyy") & "' "
                    Else
                        strQuery &= " And DateAdd(d, -1, ISNULL(POItemHdr.ShipDt,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))) < '" & DateTo.ToString("dd/MMM/yyyy") & "' "
                    End If
                    strQuery &= " ) "
                Next
                strQuery &= " ) t order by SQN "
            End If

            If (Trim(strQryTotal) <> "") Then
                strQuery &= "  Select " & strQryTotal & " from ( " & strView & " ) a "
            End If



            ds = CommonFxn.GetData(strQuery)

            If IsNothing(ds) Then Return "-- None --"
            If ds.Tables(0).Rows.Count < 1 Then Return "-- None --"
            ' ------------------------------------------------------------

            Dim intTotalCount(intColCount - 1) As Integer

            ' --- Display Table --------------------------------
            strDisplayString = "<table width='100%' border='0' cellpadding='2' cellspacing='0'>" & vbNewLine

            ' --- Header --------------------------------
            strDisplayString &= "<tr>" & vbNewLine
            strClass = "BorderTop BorderRightWhite silver questions Bold"
            For intColLoop = 0 To intColCount - 1
                strDisplayString &= "<td width='1%' valign='middle' align='center' class='" & IIf((intColLoop <> intColCount - 1), strClass, strClass + " BorderRight") & "'>" & vbNewLine
                strDisplayString &= strColumns(intColLoop)
                strDisplayString &= "</td>" & vbNewLine
            Next
            strDisplayString &= "</tr>" & vbNewLine

            ' --- Data  --------------------------------
            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                strHDID = Trim(ds.Tables(0).Rows(intLoop).Item("hdID"))
                strSetText = Trim(ds.Tables(0).Rows(intLoop).Item("Ds1"))
                strClass = "BorderRight questext"
                strClass = strClass + IIf(intLoop Mod 2 = 0, " bg27", " silverLight")
                strDisplayString &= "<tr>" & vbNewLine
                strDisplayString &= "<td nowrap width='20%' valign='middle' align='left' class='" & IIf(("__ZZZ99999__".IndexOf(strHDID) < 0), strClass, strClass + " Bold") + " BorderLeft" & "'>" & vbNewLine
                strDisplayString &= strSetText
                strDisplayString &= "</td>" & vbNewLine
                For intColLoop = 2 To intColCount
                    strCol = "Ds" + CType(intColLoop, String)
                    intCount = CType(Trim(ds.Tables(0).Rows(intLoop).Item(strCol)), Integer)
                    strDisplayString &= "<td width='1%' valign='middle' align='right'class='" & IIf(("__ZZZ99999__".IndexOf(strHDID) < 0), strClass, strClass + " Bold") & "'>"
                    strAnchorString = ""

                    If intCount > 0 Then
                        strHDID = IIf(("__ZZZ99999__".IndexOf(strHDID) < 0), strHDID, "")
                        strSetText = IIf(("__ZZZ99999__".IndexOf(strHDID) < 0), strSetText, "")
                        strParam1 = ""
                        strParam2 = ""
                        If (strReportType = "CollectionWise") Then
                            strParam1 = Trim(ds.Tables(0).Rows(intLoop).Item("ItemShow"))
                            strSetText = strSetText.Replace("- ", "")
                        End If
                        If (strReportType = "StatusWise") Then
                            strParam1 = Trim(ds.Tables(0).Rows(intLoop).Item("FromDate"))
                            strParam2 = Trim(ds.Tables(0).Rows(intLoop).Item("ToDate"))
                        End If
                        strAnchorString = "href='javascript:OpenReport(" _
                            & Chr(34) & strReportType & Chr(34) & ", " _
                            & Chr(34) & strCol & Chr(34) & ", " _
                            & Chr(34) & strHDID & Chr(34) & ", " _
                            & Chr(34) & Replace(Replace(Replace(Replace(strSetText, "#", "%23"), "&", "%26"), Chr(34), ""), "'", "") & Chr(34) & ", " _
                            & Chr(34) & strParam1 & Chr(34) & ", " _
                            & Chr(34) & strParam2 & Chr(34) & ")'"
                    End If
                    strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                    strDisplayString &= Format(intCount, "0")
                    strDisplayString &= "</a></td>" & vbNewLine

                Next
                strDisplayString &= "<tr>" & vbNewLine
            Next
            ' -------------------Total-----------------------------------------

            If ds.Tables(1).Rows.Count > 0 Then
                strClass = "BorderTop BorderBottom BorderRight questions Bold XXSmall"
                strDisplayString &= "<td nowrap width='20%' valign='middle' align='left' class='" & strClass + " BorderLeft" & "'>" & vbNewLine
                strDisplayString &= "Total"
                strDisplayString &= "</td>" & vbNewLine
                For intLoop = 2 To intColCount
                    strCol = "Ds" + CType(intLoop, String)
                    intCount = CType(Trim(ds.Tables(1).Rows(0).Item(strCol)), Integer)
                    strDisplayString &= "<td width='1%' valign='middle' align='right' class='" & strClass & "'>"
                    strAnchorString = ""
                    If intCount > 0 Then
                        strParam1 = IIf((strReportType = "CollectionWise"), "9", "0")
                        strParam2 = ""
                        If (strReportType = "StatusWise") Then
                            strParam1 = Trim(ds.Tables(0).Rows(intLoop).Item("FromDate"))
                            strParam2 = Trim(ds.Tables(0).Rows(intLoop).Item("ToDate"))
                        End If
                        strAnchorString = "href='javascript:OpenReport(" _
                            & Chr(34) & strReportType & Chr(34) & ", " _
                            & Chr(34) & strCol & Chr(34) & ", " _
                            & Chr(34) & "" & Chr(34) & ", " _
                            & Chr(34) & "" & Chr(34) & ", " _
                            & Chr(34) & strParam1 & Chr(34) & ", " _
                            & Chr(34) & strParam2 & Chr(34) & ")'"
                    End If
                    strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                    strDisplayString &= Format(intCount, "0")
                    strDisplayString &= "</a></td>" & vbNewLine
                Next
            End If
            

            strDisplayString &= "</table>" & vbNewLine
            ' ===============================================================================================

            Return strDisplayString
        End Function

        Private Function GetColumnVisibility(ByVal dt As DataTable, ByVal strActTypeID As String) As String
            Dim i As Integer
            Dim strColumns As String
            Dim dRow() As DataRow

            strColumns = ""
            For i = 0 To 8
                dRow = dt.Select("ActivityTypeID = '" & strActTypeID & "' And ExceptionType = " & i & " ")
                strColumns &= IIf(dRow.Length > 0, "1", "0")
            Next
            Return strColumns
        End Function
    End Class
End Namespace