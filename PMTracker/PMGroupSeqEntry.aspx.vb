Namespace BuyerEaseBH
    Partial Class PMGroupSeqEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public DataSet As DataSet
        Public dtHdr, dtGroupActivity As DataTable
        Public strOptionID, strHdrID As String
        Public intDtFormat, intMode, intCloseMe As Integer
        Public blnRefresh As Boolean

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strHdrID = Trim(Request("HdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")

            Me.Title = IIf(Trim(dtHdr.Rows(0).Item("TeamID")) = "", "Product Development Group", Trim(dtHdr.Rows(0).Item("Team")))

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " L O A D          D A T A "

        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim blnEdit As Boolean

            strQry = " Select PTH.pRowID, PTH.ProjectDescr, PTH.CreationDate, " & _
                     " PTH.Status, PTH.BuyerContact, PTH.TargetDate, " & _
                     " ISNULL(PTH.TeamID,'') As TeamID, ISNULL(PTH.CustomerID,'') As CustomerID, " & _
                     " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(TH.TeamDescr,'') As Team " & _
                     " From ProjectTrackerHdr PTH " & _
                     " Left Join AssoHeader Cust On Cust.pRowID = PTH.CustomerID " & _
                     " Left Join TeamHdr TH On TH.pRowID = PTH.TeamID " & _
                     " Where PTH.pRowID = '" & Trim(strHdrID) & "'"

            strQry &= "            " & Chr(253) & "            " & _
                    " Select pRowID, GroupActivity, SeqNo " & _
                    " From ProjectTrackerGroupActivityMst " & _
                    " Where HdrID = '" & Trim(strHdrID) & "' " & _
                    " Order by SeqNo "

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)
            dtGroupActivity = DataSet.Tables(1)

            ' ---- Set Mode ----------------------------------------------------
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

            If intMode = 1 Then
                If CommonFxn.User.ContactType > 0 Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            Else
                intMode = IIf(blnEdit, 2, 0)
            End If

            '-----------------------------------------
            btnSubmit.Visible = intMode > 0
            Return True
        End Function

#End Region

#Region " S A V E            D A T A   "

        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnGrpActDirty As Boolean
            Dim i As Integer
            Dim Qry As String

            ' -- Get Form Values to Datatables --------------------------
            blnGrpActDirty = GetGroupActivities()
            ' -----------------------------------------------------------

            ' -- Connect to Database ------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            ' -----------------------------------------------------------

            ' -- Save Group Activity ----------------------------------------------
            If blnGrpActDirty Then
                For i = 0 To dtGroupActivity.Rows.Count - 1
                    If Trim(dtGroupActivity.Rows(i).Item("pRowID")) <> "" Then
                        Qry = " Update ProjectTrackerGroupActivityMst Set" & _
                            " SeqNo = " & dtGroupActivity.Rows(i).Item("SeqNo") & ", " & _
                            " recEnable = 1, recDirty = 1, " & _
                            " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(dtGroupActivity.Rows(i).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(Qry, Trim(dtGroupActivity.Rows(i).Item("pRowID")), "Updation", "ProjectTrackerGroupActivityMst") < 0 Then
                            ErrorCode2Msg("Could not update the Group Activity")
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Exit Sub
                        End If
                    End If
                Next
            End If
            ' ---------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            LoadDataTables()
            ErrorCode2Msg()
            blnRefresh = True
            ' ---------------------------------------------------------------------

        End Sub

        Private Function GetGroupActivities() As Boolean
            Dim strTemp, arrTemp(), arrval() As String
            Dim dr(), Ndr As DataRow
            Dim i As Integer

            'Updating the DataTable
            strTemp = Trim(Request("hdSaveActivity"))
            If Trim(strTemp) = "" Then Exit Function

            arrTemp = Split(strTemp, "|~!")
            For i = 0 To arrTemp.Length - 1
                arrval = Split(arrTemp(i), "|")
                If arrval.Length < 5 Then ReDim Preserve arrval(4)
                If Trim(arrval(2)) <> "" Then
                    dr = dtGroupActivity.Select("pRowID = '" & Trim(arrval(3)) & "' and SeqNo = " & Val(arrval(4)) & "")
                    'If dr.Length = 0 Then
                    '    Ndr = dtActivity.NewRow()
                    '    Ndr("pRowID") = ""
                    '    Ndr("ActivityID") = Trim(arrval(10))
                    '    Ndr("ActivityDescr") = Trim(arrval(2))
                    '    Ndr("SeqNo") = Val(arrval(0))
                    '    Ndr("NotRqdForRepeat") = Trim(arrval(6))
                    '    Ndr("ResponsibilityID") = Trim(arrval(7))
                    '    Ndr("RemoveFlag") = Val(arrval(4))
                    '    Ndr("StartsAfter") = Val(arrval(8))
                    '    Ndr("DaysReqd") = Val(arrval(9))
                    '    Ndr("recDirty") = 1
                    '    dtActivity.Rows.Add(Ndr)
                    '    GetGroupActivities = True
                    'Else
                    If dr.Length > 0 Then
                        If Trim(dr(0).Item("GroupActivity")) <> Trim(arrval(2)) _
                                Or dr(0).Item("SeqNo") <> Val(arrval(0)) Then

                            dr(0).Item("GroupActivity") = Trim(arrval(2))
                            dr(0).Item("SeqNo") = Val(arrval(0))
                            GetGroupActivities = True
                        End If
                    End If
                End If
            Next
        End Function

#End Region

#Region " E R R O R           M E S S A G E  "
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css' >.MultiListBox { BEHAVIOR: url(HTC/GroupActivity.htc) } </style>	" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PMGROUPSEQENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

    
End Namespace
