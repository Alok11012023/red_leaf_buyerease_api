Namespace BuyerEaseBH

    Partial Class PMNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset, TempDataset As New DataSet
        Public dtDtl, dtVen As DataTable
        Public strOptionID, strSql, strPORowID, strRemoveStatus As String
        Public intDtFormat, intPageSize, intMode, intOpenMode, j, intLoop, i As Integer

        Public POFxn As POClass
        '------------------------------------------------------------

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            '-----------------------------------------

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            Me.Title = "Product Development Group - Tracker"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function LoadTables(Optional ByVal strList As String = "") As DataTable
            Dim strTempValue As String
            Dim Qry As String
            Dim dsTemp As DataSet

            Qry = " Select * From UserMaster UM " & _
                " Left Join SubTeamHdr SHdr On Shdr.HeadUserID = UM.pUserID " & _
                " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "' " & _
                " And SHdr.UserType = '05' "
            dsTemp = CommonFxn.GetData(Qry)

            strSql = " Select Hdr.pRowID, Hdr.ProjectDescr, Hdr.TargetDate, " & _
                " Hdr.BuyerContact,Hdr.CreationDate, " & _
                " ISNULL(Hdr.TeamID,'') As TeamID, ISNULL(Hdr.CustomerID,'') As CustomerID, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(TH.TeamDescr,'') As Team , " & _
                " ISNULL(Tbl.UserName,'') As ProjectLead, '' as VendorParticipating " & _
                " From ProjectTrackerHdr Hdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Hdr.CustomerID " & _
                " Left Join TeamHdr TH On TH.pRowID = Hdr.TeamID " & _
                " Left Join (Select MR.HdrID, UM.UserName " & _
                "           From ProjectTrackerMR MR " & _
                "           Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                "           Left Join UserMaster UM On UM.pUserID=Shdr.HeadUserID " & _
                "           Where MR.ProjectLead = 1) Tbl On Tbl.HdrID = Hdr.pRowID " & _
                " Where 1=1 "

            If dsTemp.Tables(0).Rows.Count = 0 Then
                strSql &= " And Hdr.pRowID In (Select MR.HdrID " & _
                    " From ProjectTrackerMR MR " & _
                    " Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                    " Left Join UserMaster UM On UM.pUserID = Shdr.HeadUserID " & _
                    " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "') "
            End If

            If strList <> "" Then strSql &= " And " & strList

            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'" & _
                    " Or Hdr.pRowID In (Select Ven.HdrID " & _
                    "                   From ProjectTrackerVendor Ven " & _
                    "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                    "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%'  And Ven.chkActive = 1))"
            End If


            strSql &= " Order By Cust.DisplayName, Hdr.BuyerContact, TH.TeamDescr, " & _
                      " Tbl.UserName, Hdr.CreationDate desc"
            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

            ''To make Vendor String
            For i = 0 To dtDtl.Rows.Count - 1
                strSql = " Select PVen.HdrID, ISNULL(PVen.VendorID,'') As VendorID, " & _
                        " ISNULL(ASS.DisplayName,'') As Vendor " & _
                        " From ProjectTrackerVendor PVen " & _
                        " Left Join AssoHeader ASS On ASS.pRowID = PVen.VendorID " & _
                        " Where PVen.HdrID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "'" & _
                        "   And PVen.chkActive = 1 "

                TempDataset = CommonFxn.GetData(strSql)
                dtVen = TempDataset.Tables(0)

                strTempValue = ""
                If dtVen.Rows.Count > 0 Then
                    For intLoop = 0 To dtVen.Rows.Count - 1
                        If InStr(Trim(strTempValue), Trim(dtVen.Rows(intLoop).Item("Vendor"))) = 0 Then
                            strTempValue &= IIf(Trim(strTempValue) = "", "", ", ") _
                                             & Trim(dtVen.Rows(intLoop).Item("Vendor"))
                        End If
                    Next
                End If
                dtDtl.Rows(i).Item("VendorParticipating") = Trim(strTempValue)
            Next
            LoadTables = dtDtl
        End Function
        Private Sub FillPageCombo()
            Dim intLoop, intCount, intPage, intPageNo As Int16
            Dim strCboText, strCboValue, strKey, strText As String
            Dim dtTemp As DataTable
            Dim litem As ListItem

            strCboValue = "" : strCboText = "" : strText = ""

            dtTemp = LoadTables()
            cboPage.Items.Clear()
            intPage = 0 : intCount = 0 : intPageNo = 0
            If dtTemp Is Nothing Then Exit Sub

            For intLoop = 0 To dtTemp.Rows.Count - 1
                If Val(dtTemp.Rows.Count) >= 0 Then
                    strKey = dtTemp.Rows(intLoop).Item("pRowID")
                    strText = dtTemp.Rows(intLoop).Item("ProjectDescr")

                    strCboValue &= IIf(Trim(strCboValue) = "", "", ", ") & "'" & strKey & "'"
                    intCount += 1



                    If intCount = 1 Then
                        strCboText = (intPage + 1) & " [" & strText & " - "
                    End If

                    If intCount = intPageSize Then
                        litem = New ListItem()
                        litem.Text = strCboText & strText & " ]"
                        litem.Value = " Hdr.pRowID  in (" & strCboValue & ")"
                        cboPage.Items.Add(litem)
                        intPage = intPage + 1
                        intCount = 0 : strCboValue = ""
                    End If
                End If
            Next

            If intCount >= 1 Then
                litem = New ListItem()
                litem.Text = strCboText & strText & " ]"
                litem.Value = " Hdr.pRowID  in (" & strCboValue & ")"
                cboPage.Items.Add(litem)
            End If

            If cboPage.Items.Count > 0 Then
                cboPage.SelectedIndex = intPageNo
            End If

            cboPage.Visible = cboPage.Items.Count > 1
            btnPageGo.Visible = cboPage.Items.Count > 1
            btnPageBack.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex > 0
            btnPageNext.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex < cboPage.Items.Count - 1
        End Sub
#End Region

#Region " D I S P L A Y               D A T A"

        Public Sub FillGrid()

        End Sub
#End Region

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            FillPageCombo()
            btnPageGo_ServerClick(sender, e)
        End Sub

      
        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim i, intLoop, intCanDelete As Int16
            Dim strQry, arrCheck(), arrChk(), strFilePath As String

            arrCheck = Request.Form.GetValues("chkSelect")
            For i = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(i), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
                If intCanDelete >= 0 Then
                    intCanDelete = IIf(CommonFxn.CheckForeignKey("ProjectTrackerHdr", "", arrChk(0)), -1, 0)
                End If

                '-----------------------Deletion of Project -------------------------
                ' -- Comment (Vendor Activity)-----------
                strQry = "Select pRowID, Attachment " & _
                    " From Comment " & _
                    " Where ContextType = '93' " & _
                    " And ContextID In (Select pRowID From ProjectTrackerVendorActivity " & _
                    "                   Where HdrID = '" & Trim(arrChk(0)) & "') "

                Dataset = CommonFxn.GetData(strQry)

                If Dataset.Tables(0).Rows.Count > 0 Then
                    For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                        strQry = "Delete from CommentLog Where CommentHdrID = '" & Trim(Dataset.Tables(0).Rows(intLoop).Item("pRowID")) & "' "
                        intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(Dataset.Tables(0).Rows(0).Item("pRowID")), "Deletion", "CommentLog")

                        If Trim(Dataset.Tables(0).Rows(intLoop).Item("Attachment")) <> "" Then
                            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Comment\" & Trim(Dataset.Tables(0).Rows(intLoop).Item("Attachment"))
                            IO.File.Delete(strFilePath)
                        End If
                        
                    Next
                End If

                If intCanDelete >= 0 Then
                    If Dataset.Tables(0).Rows.Count > 0 Then
                        For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                            strQry = " Delete from Comment " & _
                                " where ContextID = '" & Trim(Dataset.Tables(0).Rows(intLoop).Item("pRowID")) & "' " & _
                                " And ContextType = '93'"
                            intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(Dataset.Tables(0).Rows(intLoop).Item("pRowID")), "Deletion", "Comment")
                        Next
                    End If
                    
                End If
                ' ---------------------------------------

                'ProjectTrackerVendorActivity
                If intCanDelete >= 0 Then
                    strQry = "Delete From ProjectTrackerVendorActivity " & _
                        " Where HdrID = '" & Trim(arrChk(0)) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(arrChk(0)), "Deletion", "ProjectTrackerVendorActivity")
                End If

                ' -- Comment (Activity) -----------------
                strQry = "Select pRowID, Attachment " & _
                    " From Comment " & _
                    " Where ContextType = '92' " & _
                    " And ContextID In (Select pRowID From ProjectTrackerActivity " & _
                    "           Where HdrID = '" & Trim(arrChk(0)) & "') "
                Dataset = CommonFxn.GetData(strQry)

                If Dataset.Tables(0).Rows.Count > 0 Then
                    For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                        strQry = "Delete from CommentLog Where CommentHdrID = '" & Trim(Dataset.Tables(0).Rows(intLoop).Item("pRowID")) & "' "
                        intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(Dataset.Tables(0).Rows(0).Item("pRowID")), "Deletion", "CommentLog")

                        If Trim(Dataset.Tables(0).Rows(intLoop).Item("Attachment")) <> "" Then
                            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Comment\" & Trim(Dataset.Tables(0).Rows(intLoop).Item("Attachment"))
                            IO.File.Delete(strFilePath)
                        End If
                        
                    Next
                End If

                If intCanDelete >= 0 Then
                    If Dataset.Tables(0).Rows.Count > 0 Then
                        For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                            strQry = "Delete from Comment " & _
                            " where ContextID = '" & Trim(Dataset.Tables(0).Rows(0).Item("pRowID")) & "' " & _
                            " And ContextType = '92'"
                            intCanDelete = CommonFxn.ExecuteQuery(strQry, Trim(Dataset.Tables(0).Rows(0).Item("pRowID")), "Deletion", "Comment")
                        Next
                    End If
                End If
                ' ---------------------------------------

                'ProjectTrackerActivity
                If intCanDelete >= 0 Then
                    strQry = "Delete From ProjectTrackerActivity " & _
                        " Where HdrID = '" & Trim(arrChk(0)) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "ProjectTrackerActivity")
                End If

                'ProjectTrackerGroupActivityMst
                If intCanDelete >= 0 Then
                    strQry = "Delete From ProjectTrackerGroupActivityMst " & _
                        " Where HdrID = '" & Trim(arrChk(0)) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "ProjectTrackerGroupActivityMst")
                End If

                'ProjectTrackerVendor
                If intCanDelete >= 0 Then
                    strQry = "Delete From ProjectTrackerVendor " & _
                        " Where HdrID = '" & Trim(arrChk(0)) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "ProjectTrackerVendor")
                End If

                'ProjectTrackerMR
                If intCanDelete >= 0 Then
                    strQry = "Delete From ProjectTrackerMR " & _
                        " Where HdrID = '" & Trim(arrChk(0)) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "ProjectTrackerMR")
                End If

                ' -- Comment (Project) ------------------
                strQry = "Select pRowID, Attachment from Comment Where ContextID='" & arrChk(0) & "' and ContextType = '91'"
                Dataset = CommonFxn.GetData(strQry)

                If Dataset.Tables(0).Rows.Count > 0 Then
                    For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                        strQry = "Delete from CommentLog Where CommentHdrID = '" & Dataset.Tables(0).Rows(intLoop).Item("pRowID") & "' "
                        intCanDelete = CommonFxn.ExecuteQuery(strQry, Dataset.Tables(0).Rows(0).Item("pRowID"), "Deletion", "CommentLog")

                        If Trim(Dataset.Tables(0).Rows(intLoop).Item("Attachment")) <> "" Then
                            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Comment\" & Trim(Dataset.Tables(0).Rows(intLoop).Item("Attachment"))
                            IO.File.Delete(strFilePath)
                        End If
                        
                    Next
                End If

                If intCanDelete >= 0 Then
                    strQry = "Delete from Comment where ContextID = '" & arrChk(0) & "' and ContextType = '91'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "Comment")
                End If
                ' ---------------------------------------

                'ProjectTrackerHdr
                If intCanDelete >= 0 Then
                    strQry = "Delete From ProjectTrackerHdr " & _
                        " Where pRowID = '" & Trim(arrChk(0)) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, arrChk(0), "Deletion", "ProjectTrackerHdr")
                End If

                If intCanDelete >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(intCanDelete >= 0, 1, 0) & "`" & arrChk(1)
            Next
            btnSearchGo_ServerClick(sender, e)
        End Sub

        Protected Sub btnPageGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageGo.ServerClick
            btnPageBack.Visible = cboPage.SelectedIndex > 0
            btnPageNext.Visible = cboPage.SelectedIndex < cboPage.Items.Count - 1
            If cboPage.Items.Count > 0 Then
                dtDtl = LoadTables(cboPage.SelectedValue)
            Else
                dtDtl = LoadTables("1=2")
            End If
        End Sub

        Protected Sub btnPageNext_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If cboPage.SelectedIndex < cboPage.Items.Count - 1 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex + 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub

        Protected Sub btnPageBack_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If cboPage.SelectedIndex > 0 Then
                cboPage.SelectedIndex = cboPage.SelectedIndex - 1
            End If
            btnPageGo_ServerClick(sender, e)
        End Sub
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
            sbScript.Append(" InitJS('PMNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------  

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
