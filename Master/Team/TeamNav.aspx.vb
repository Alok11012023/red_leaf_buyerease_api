Namespace BuyerEaseBH

    Partial Class TeamNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset As New DataSet
        Public dtHdr As DataTable
        Public strOptionID, strRemoveStatus, strSearch, strTeamList, strpRowID, strTeamType As String

        Public intPageSize, intSelectedPage, intTotalPages, intDelete, intMode, intOpenMode As Integer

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here  
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intMode = Request("Mode")
            strpRowID = Trim(Request("pRowID"))
            strTeamType = Trim(Request("TeamType"))
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then
                FillTeamCombo()
                FrontObject.FindDropDown(cboTeamType, Format(Val(strTeamType), "00"))
            End If
            FillData()
            cboTeamType.Visible = Trim(strTeamType) = ""
            ' btnEnable.Attributes.Add("onclick", "return callSubmit()")
            'btnDisable.Attributes.Add("onclick", "return callSubmit()")
            'btnRemove.Attributes.Add("onclick", "return callSubmit()")

            Me.Title = cboTeamType.SelectedItem.Text
        End Sub

        Private Sub Buttgo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Buttgo.ServerClick, cboTeamType.SelectedIndexChanged
            intSelectedPage = 0
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillTeamCombo()
            Dim strQry As String
            strQry = " Select sys.SubID, ISNULL(ur.SubDescr,sys.SubDescr) As SubDescr, 1 As recType, sys.AddOnInfo " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And ISNULL(ur.numVal1,sys.numVal1)=1 " & _
                "        Union             " & _
                " Select '99', 'Division (Team or Business-Unit)', 0 As recType, '' As AddOnInfo " & _
                " Order by recType, sys.AddOnInfo, sys.SubID "
            Dataset = CommonFxn.GetData(strQry)
            FrontObject.FillDropDown(cboTeamType, Dataset.Tables(0))
        End Sub
        Public Function GetTeamName(ByVal strCboVal As String) As String
            Dim strQry As String
            Dim dsss As DataSet
            strQry = " Select ISNULL(ur.SubDescr,sys.SubDescr) As SubDescr " & _
                " From SysData22 sys " & _
                " Left Join userData22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
                " Where sys.GenID='35' And sys.MainID='00' And sys.SubID='" & strCboVal & "' And ISNULL(ur.numVal1,sys.numVal1)=1 "
            dsss = CommonFxn.GetData(strQry)
            If dsss.Tables(0).Rows.Count > 0 Then Return dsss.Tables(0).Rows(0).Item(0)

            Select Case Val(strCboVal)
                Case 1
                    Return "M R"
                Case 2
                    Return "L R"
                Case 3
                    Return "Q R"
                Case 4
                    Return "Q P A"
            End Select
            Return "Team"
        End Function
        Private Sub FillData(Optional ByVal strProcRange As String = "")
            Dim strSql As String

            ' -- Load Header ---------------------------------------------------------------
            If cboTeamType.SelectedValue = "99" Then            ' Main Team
                strSql = " Select ISNULL(Hdr.pRowID,'') As pRowID, ISNULL(Hdr.TeamDescr,'') As TeamName, " & _
                    " ISNULL(Hdr.CoUserID,'') As CoUserID, ISNULL(UMst.UserName,'') As CoUserName, " & _
                    " Hdr.recEnable, Space(5000) As TeamList01, Space(5000) As TeamList02, " & _
                    " Space(5000) As TeamList03, Space(5000) As TeamList04 " & _
                    " From TeamHdr Hdr " & _
                    " Left Join UserMaster UMst on UMst.pUserID = Hdr.CoUserID " & _
                    " Where 1=1 "

                If Trim(strProcRange) <> "" Then strSql &= " And Hdr.pRowID in (" & strProcRange & ") "
                If Trim(TxtSearch.Value) <> "" Then
                    strSql &= " And (Hdr.TeamDescr like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                        "   Or UMst.UserName like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                        "   Or Hdr.pRowID in (Select td.TeamHdrID From TeamDtl td, SubTeamDetail sd " & _
                        "               Where sd.SubTeamHdrID = td.SubTeamID And td.TeamHdrID = Hdr.pRowID " & _
                        "                   And sd.UserName like '%" & Replace(TxtSearch.Value, "'", "''") & "%') " & _
                        " ) "
                End If
                strSql &= " Order by TeamName "
            Else                                                ' Sub Team
                strSql = "Select ISNULL(Hdr.pRowID,'') as pRowID, ISNULL(Hdr.HeadUserID,'') as HeadUserID, " & _
                    " ISNULL(Hdr.UserName,'') TeamName, Hdr.recEnable, Space(5000) as TeamList " & _
                    " From SubTeamHeader Hdr " & _
                    " Where Hdr.UserType = '" & cboTeamType.SelectedValue & "' "

                If Trim(strProcRange) <> "" Then strSql &= " And Hdr.pRowID in (" & strProcRange & ") "
                If Trim(TxtSearch.Value) <> "" Then
                    strSql &= " And (Hdr.UserName like '%" & Replace(TxtSearch.Value, "'", "''") & "%' " & _
                        " Or Hdr.pRowID in (Select sd.SubTeamHdrID From SubTeamDetail sd " & _
                        "               Where sd.SubTeamHdrID = Hdr.pRowID " & _
                        "                   And sd.UserName like '%" & Replace(TxtSearch.Value, "'", "''") & "%') " & _
                        " ) "
                End If
                strSql &= " Order by TeamName "
            End If
            Dataset = CommonFxn.GetData(strSql)
            dtHdr = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtHdr.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------

            If Trim(strProcRange) = "" Then Exit Sub
            ' ------------------------------------------------------------------------------

            ' -- Load Details --------------------------------------------------------------
            Dim intLoop, intLoop1 As Integer
            Dim strValue, strValue01, strValue02, strValue03, strValue04 As String
            If cboTeamType.SelectedValue = "99" Then            ' Main Team
                For intLoop = 0 To dtHdr.Rows.Count - 1
                    strSql = "Select td.UserType, td.SubTeamID, ISNULL(st.UserName,'') As SubTeamDescr " & _
                        " From TeamDtl td " & _
                        " Inner Join SubTeamHeader st on st.pRowID = td.SubTeamID " & _
                        " Where td.TeamHdrID = '" & dtHdr.Rows(intLoop).Item("pRowID") & "' And td.UserType = '01' " & _
                        " Order by SubTeamDescr "
                    Dataset = CommonFxn.GetData(strSql)

                    strValue = "" : strValue01 = "" : strValue02 = "" : strValue03 = "" : strValue04 = ""
                    For intLoop1 = 0 To Dataset.Tables(0).Rows.Count - 1
                        strValue = "<a class='questions' href='javascript:jsShowDetail(" _
                            & Chr(34) & Dataset.Tables(0).Rows(intLoop1).Item("UserType") & Chr(34) & "," _
                            & Chr(34) & Dataset.Tables(0).Rows(intLoop1).Item("SubTeamID") & Chr(34) & ",2)'>" _
                            & Dataset.Tables(0).Rows(intLoop1).Item("SubTeamDescr") & "</a>"
                        Select Case Trim(Dataset.Tables(0).Rows(intLoop1).Item("UserType"))
                            Case "01"               ' MR
                                strValue01 &= IIf(Trim(strValue01) = "", "", ", ") & strValue
                            Case "02"               ' QR
                                strValue02 &= IIf(Trim(strValue02) = "", "", ", ") & strValue
                            Case "03"               ' LR
                                strValue03 &= IIf(Trim(strValue03) = "", "", ", ") & strValue
                            Case "04"               ' QPA
                                strValue04 &= IIf(Trim(strValue04) = "", "", ", ") & strValue
                        End Select
                    Next
                    dtHdr.Rows(intLoop).Item("TeamList01") = strValue01
                    dtHdr.Rows(intLoop).Item("TeamList02") = strValue03
                    dtHdr.Rows(intLoop).Item("TeamList03") = strValue02
                    dtHdr.Rows(intLoop).Item("TeamList04") = strValue04
                Next
            Else                                                ' Sub Team
                For intLoop = 0 To dtHdr.Rows.Count - 1
                    strSql = "Select sd.UserID, ISNULL(um.UserName,'') As UserName " & _
                        " From SubTeamDtl sd " & _
                        " Inner Join UserMaster um on um.pUserID = sd.UserID " & _
                        " Where sd.SubTeamHdrID = '" & dtHdr.Rows(intLoop).Item("pRowID") & "' " & _
                        " Order by UserName "
                    Dataset = CommonFxn.GetData(strSql)

                    strValue = "" : strValue01 = ""
                    For intLoop1 = 0 To Dataset.Tables(0).Rows.Count - 1
                        strValue = "<a class='questions' href='javascript:jsShowDetail(" _
                                    & Chr(34) & "98" & Chr(34) & "," _
                                    & Chr(34) & Dataset.Tables(0).Rows(intLoop1).Item("UserID") & Chr(34) & ",2)'>" _
                                & Dataset.Tables(0).Rows(intLoop1).Item("UserName") & "</a>"
                        strValue01 &= IIf(Trim(strValue01) = "", "", ", ") & strValue
                    Next
                    dtHdr.Rows(intLoop).Item("TeamList") = strValue01
                Next
            End If
            ' ------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub

            iAction = Val(Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then

                    If cboTeamType.SelectedValue = "99" Then
                        If intJobDone >= 0 Then
                            strQry = "Delete from TeamDtl where TeamHdrID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "TeamDtl")
                        End If
                        If intJobDone >= 0 Then
                            strQry = "Delete from TeamHdr where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "TeamHdr")
                        End If

                    Else
                        If intJobDone >= 0 Then
                            strQry = "Delete from SubTeamDtl where SubTeamHdrID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "SubTeamDtl")
                        End If
                        If intJobDone >= 0 Then
                            strQry = "Delete from SubTeamHdr where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "SubTeamHdr")
                        End If
                    End If

                ElseIf iAction = 1 Or iAction = 2 Then
                    If cboTeamType.SelectedValue = "99" Then
                        If intJobDone >= 0 Then
                            strQry = "Update TeamHdr set recEnable = " & (iAction - 1) & " " & _
                                " where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, cboTeamType.SelectedValue & "|" & arrChk(0), IIf(iAction < 2, "Disabled", "Enabled"), "Team Master")
                        End If

                    Else
                        If intJobDone >= 0 Then
                            strQry = "Update SubTeamHdr set recEnable = " & (iAction - 1) & " " & _
                                " where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, cboTeamType.SelectedValue & "|" & arrChk(0), IIf(iAction < 2, "Disabled", "Enabled"), "Team Master")
                        End If
                    End If
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intJobDone >= 0, 1, 0) & "`" & arrChk(1)
            Next
            FillData()
        End Sub
        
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
            sbScript.Append(" InitJS('TEAMNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            
            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '---------------------------------------------------------------------------------

            ''-----------BulkAction-----------------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkname_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkname_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE team.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected team(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" function pload() { " & vbNewLine)
            If Not Page.IsPostBack And intOpenMode <> 1 Then
                sbScript.Append("  jsSetWindowPosition(780, wHeight=screen.availHeight - 4, true);" & vbNewLine)
            End If
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)

            ''-----------BulkActionEnd-----------------------------------------------------------
            sbScript.Append("function jsShowDetail(jTeamType, jTeamID, jMode){" & vbNewLine)
            ' sbScript.Append("   var jParam = jsFixURL(GetValueByID('TxtSearch'),false); " & vbNewLine) ' Not using in TeamEntry.aspx & SubTeamEntry.aspx Ashish
            sbScript.Append("   switch (jTeamType) {" & vbNewLine)
            sbScript.Append("       case '99':              // Team" & vbNewLine)
            sbScript.Append("           OpenFormParamEx(jRootPath + '/Master/Team/TeamEntry.aspx', 'OptionID=" & strOptionID & "&TeamType='+jTeamType+'&pRowID='+jTeamID+'&Mode='+jMode+'&Param=','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       case '98':     // User" & vbNewLine)
            sbScript.Append("           OpenFormParamEx(jRootPath + '/Master/UserMaster/UserEntry.aspx', 'OptionID=301083000&UserID='+jTeamID+'','_blank','toolbars=no, scrollbars, status');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       default:" & vbNewLine)
            sbScript.Append("           OpenFormParamEx(jRootPath + '/Master/Team/SubTeamEntry.aspx', 'OptionID=" & strOptionID & "&TeamType='+jTeamType+'&pRowID='+jTeamID+'&Mode='+jMode+'&Param=','_blank','toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("     }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
