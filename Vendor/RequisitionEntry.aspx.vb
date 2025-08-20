Namespace BuyerEaseBH

    Partial Class RequisitionEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet, ds As New DataSet()
        Public dtReqHdr, dtFormConfig, dtItemList, dtRef As DataTable
        Public intMode, intAction, intDtFormat, IsColor, IsWidth, iStatus As Integer
        Public strFrmState, strpRowID, strOptionID, strCatgID, strItemType, strCallingRef, strAuditLog, strAnchorStringDtl As String
        Public blnEditItem, blnApprove As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(RequisitionEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Response.Redirect(CommonFxn.GLogin)
            End If

            'CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
            '    Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")
            intMode = Val(Request("intMode"))

            strpRowID = Trim(Request("pRowID"))

            If Not IsNothing(Request("hdpRowID")) Then strpRowID = Trim(Request("hdpRowID"))
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("dateformat") = 2, 2, 1)

            If Not FillDetail() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return callsubmit()")
            'btnCopy.Attributes.Add("onclick", "return MaterialProcess_Save()")

            Me.Title = "Requisition Entry"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("REQUISITIONENTRY")
            BuildDocMenu()
            BuildClientSideScript()
        End Sub

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " Load Data "
        Private Function FillDetail() As Boolean
            Dim intLoop As Int16
            Dim strQry, strLevelString As String
            Dim Drow As DataRow

            '---- Check User Rights ----------------------------------------
            blnEditItem = False
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", strItemType) Then
                    Response.Redirect(CommonFxn.GErrorPage)
                End If
                blnEditItem = True
            Else
                blnEditItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", strItemType)
                intMode = IIf(blnEditItem, 2, 0)
            End If
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020", strItemType)
            '---------------------------------------------------------------

            ' ======== Load Data ===================================================================
            strQry = "Select hdr.pRowID, hdr.recAddDt, Case hdr.Status When 0 Then 'Open' When 70 Then 'Approved' When 50 Then 'Cancelled' Else '' End As StatusDescr, " & vbNewLine & _
                " hdr.ReqNo, hdr.recDt, um.UserName As recUserName, ISNULL(hdr.Remarks,'') As Remarks, hdr.Status, hdr.ReqDate, " & vbNewLine & _
                " ISNULL(aprv.UserName,'') As ApprovedBy, hdr.ApprovedOn " & vbNewLine & _
                " From RequisitionHdr hdr " & vbNewLine & _
                " Inner Join UserMaster um On um.pUserID = hdr.recUser " & vbNewLine & _
                " Left Join UserMaster aprv On ISNULL(aprv.pUserID,'') = ISNULL(hdr.ApprovedBy,'') " & vbNewLine & _
                " Where hdr.pRowID = '" & Trim(strpRowID) & "' "
            '---------------------------------------------------------------

            DataSet = CommonFxn.GetData(strQry)
            dtReqHdr = DataSet.Tables(0)
            ' ======================================================================================

            '------- Set Datatable default values --------------------------
            If dtReqHdr.Rows.Count = 0 Then
                strpRowID = ""
                intMode = 1
                Drow = dtReqHdr.NewRow()
                Drow("ReqNo") = ""
                Drow("Remarks") = ""
                Drow("Status") = 0
                Drow("StatusDescr") = ""
                Drow("recAddDt") = DateTime.Now
                Drow("ReqDate") = DateTime.Now
                Drow("ApprovedBy") = ""
                'Drow("ApprovedOn") = ""
                dtReqHdr.Rows.Add(Drow)
            Else
                iStatus = dtReqHdr.Rows(0)("Status")
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtReqHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtReqHdr.Rows(0).Item("recAddDt") < dtReqHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtReqHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtReqHdr.Rows(0).Item("recUserName"))
            End If
            '-------------------------------------------------------

            '------- Set Visibility ----------------------------------------
            btnUpdate.Visible = intMode > 0 And iStatus < 50
            btnCancel.Visible = intMode > 0 And iStatus < 50 AndAlso strpRowID <> ""
            btnApprove.Visible = intMode > 0 And iStatus < 50 And blnApprove AndAlso strpRowID <> ""
            'btnCopy.Visible = (strpRowID <> "") And btnUpdate.Visible
            btnPrint.Visible = strpRowID <> ""
            '---------------------------------------------------------------

            LoadItemList()
            Return True
        End Function

        Protected Sub LoadItemList()
            Dim strQry As String

            '-------- Load Item List ----------------------
            strQry = " Select dtl.pRowID, ISNULL(itm.ItemDescr,mat.Level1) As ItemDescr, dtl.Qty, ISNULL(dtl.Material,'') As Material, dtl.Size, ISNULL(dtl.Color,'') As Color, " & vbNewLine & _
                " dtl.ItemID, 1 As IsSelected, 1 As RecDirty, dtl.Type " & _
                " From RequisitionDtl dtl " & vbNewLine & _
                " Left Join ItemMst itm On itm.pRowID = dtl.ItemID And dtl.Type = 'I' " & vbNewLine & _
                " Left Join MaterialMst mat On mat.pRowID = dtl.ItemID And dtl.Type = 'M' " & vbNewLine & _
                " Where dtl.RequisitionHdrID = '" & strpRowID & "' "

            strQry &= "         " & Chr(253) & "        " & _
                " Select ref.pRowID, ref.POID, ref.Qty, 1 As IsSelected, POHdr.BuyerPONo, ref.RequisitionDtlID, 0 As recDirty " & _
                " From RequisitionDtl_Reference ref " & _
                " Inner Join RequisitionDtl dtl On dtl.pRowId = ref.RequisitionDtlID " & _
                " Inner Join POHdr On POHdr.pRowID = ref.POID" & _
                " Where dtl.RequisitionHdrID = '" & strpRowID & "' "
            '------------------------------------------------------ 
            ds = CommonFxn.GetData(strQry)
            dtItemList = ds.Tables(0)
            dtRef = ds.Tables(1)

            If (dtItemList.Rows.Count < 1) Then
                btnApprove.Visible = False
            End If

        End Sub

#End Region

#Region " Display Data "
        Public Sub DisplayItemList()

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemList")
            '================= Raw Material list Table ===================================================
            Response.Write("<table name='exHdrItemList' id='exHdrItemList' " _
                            & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " cellspacing='0' cellpadding='1' width='90%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "ItemList" & Chr(34) & ",true)' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgItemList' id='exImgItemList' />")
            Response.Write("&nbsp;<a id='ItemList' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ItemList" & Chr(34) & ",true)'>")
            Response.Write("Item Lists</a></td>")

            Response.Write("<td id='exItemListNot' name='exItemListNot' " _
                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                             & " align='right' class='BorderTopSilver BorderRightSilver'>&nbsp;</td>")

            Response.Write("<td nowrap colspan='2' id='exItemList' name='exItemList' align='right' valign='middle' width='1%' class='BorderTopSilver BorderRightSilver'" & _
                           " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            If iStatus < 50 Then
                Response.Write("&nbsp;<a id='aItemList' class='InputTopButton AncHomePage' href='javascript:OpenItemHelp()'> Add Item</a>&nbsp;&nbsp;|&nbsp;")
                Response.Write("<a id='aItemList' class='InputTopButton AncHomePage' href='javascript:OpenMaterialHelp()'> Add Material</a>&nbsp;&nbsp;")
            End If
            'strAnchorStringDtl = "onclick='OpenFormParamEx(" & Chr(34) & "RequisitionEntry.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&ItemTypeID=" & strItemType & "&CatgID=" & strCatgID & "&intmode=1&pRowID=" & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ");'"

            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("<tr id='exItemList' name='exItemList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td  colspan='4' width='100%' valign='top' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("<table name='Requisition_Table' id='Requisition_Table'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            'Response.Write("<td  colspan='3' width='1%' align='center' class='BorderTopSilver BorderRightSilver'>")
            'Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='4' class='FourPX BorderTopSilver'>&nbsp;")
            Response.Write("<input type='hidden' name='hdDuplicateItemList' id='hdDuplicateItemList' value='' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
            '================= End - Raw Material Table =============================================
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
#End Region


#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strReqNo As String
            Dim blnItemDirty, blnItemListDirty As Boolean

            ' -- Get The Values From Datatable -----------------------------------
            strQry = "" : blnItemDirty = Trim(strpRowID) = ""
            If blnEditItem Or Trim(strpRowID) = "" Then
                blnItemDirty = FrontObject.SetValueToDataRow(dtReqHdr.Rows(0), "Remarks", Request("Remarks"), blnItemDirty)
                blnItemDirty = FrontObject.SetValueToDataRow(dtReqHdr.Rows(0), "ReqDate", Request("txtReqDate"), blnItemDirty, "D")
                If CommonFxn.CodeGenerationLogic.IsFeedable("94") Then
                    blnItemDirty = FrontObject.SetValueToDataRow(dtReqHdr.Rows(0), "ReqNo", Request("ReqNo"), blnItemDirty)
                End If
            End If
            ' --------------------------------------------------------------------

            blnItemListDirty = GetItemList()

            If CommonFxn.CodeGenerationLogic.IsFeedable("94") Then
                If Trim(dtReqHdr.Rows(0).Item("ReqNo")) = "" Then
                    ErrorCode2Msg("Requisition No. Can Not Be Blank!")
                    Exit Sub
                End If
            End If
            If Trim(dtReqHdr.Rows(0).Item("ReqNo")) <> "" Then
                strQry = "Select pRowID From RequisitionHdr hdr " & _
                          "Where ReqNo ='" & Trim(dtReqHdr.Rows(0).Item("ReqNo")) & "' " & _
                          "And pRowID <> '" & strpRowID & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Requisition No. already Exists!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------------------
            ' --- Save Records ---------------------------------------------------
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then ErrorCode2Msg("Unable To Connect To The Database") : Exit Sub

            If blnItemDirty Then
                If Trim(strpRowID) = "" Or intMode = 1 Then
                    'Generate New pRowID, ItemNo
                    strpRowID = CommonFxn.GenerateNewID("RequisitionHdr") ''''Genrate pRowID
                    If CommonFxn.CodeGenerationLogic.IsFeedable("94") Then
                        strReqNo = Trim(dtReqHdr.Rows(0).Item("ReqNo"))
                    Else
                        strReqNo = FrontObject.removeZeros(strpRowID, 3)
                    End If
                    strQry = " Insert into RequisitionHdr (pRowID, LocID, ReqNo, ReqDate, Remarks, recUser, recAddUser) " & _
                        " Values ('" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strReqNo & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtReqHdr.Rows(0).Item("ReqDate"))) & "," & _
                        "'" & Replace(dtReqHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Requisition Header") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not insert header record!")
                        Exit Sub
                    End If
                    CommonFxn.CodeGenerationLogic.GenerateNumber("94", strpRowID)
                Else
                    strQry = "Update RequisitionHdr Set " & _
                        " Remarks='" & Replace(dtReqHdr.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " ReqDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtReqHdr.Rows(0).Item("ReqDate"))) & "," & _
                        " recUser ='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                        " Where pRowID='" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "RequisitionHdr") < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not update Requisition Header record!")
                        Exit Sub
                    End If
                End If
            End If
            ' --------------------------------------------------------------------


            ' --- Save Item List--------------------------------------------------
            If Trim(strpRowID) <> "" And blnItemListDirty Then
                If Not SaveItemList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ' ===========================================================================================================

            FillDetail()
            intAction = 1
            ErrorCode2Msg("")
        End Sub

        Private Sub btnApprove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCancel.ServerClick, btnApprove.ServerClick
            Dim strQry = "Update RequisitionHdr Set " & _
                " Status= " & IIf(CType(sender, System.Web.UI.HtmlControls.HtmlInputSubmit).Equals(btnCancel), "50", "70") & "," & _
                " recUser ='" & CommonFxn.User.ID & "', recDt=getdate() "

            If CType(sender, HtmlInputSubmit).ID = "btnApprove" Then
                strQry &= ", ApprovedBy = '" & CommonFxn.User.ID & "', ApprovedOn = getDate() "
            End If

            strQry &= " Where pRowID='" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "RequisitionHdr") < 0 Then
                ErrorCode2Msg("Could not update Requisition Header record!")
                Exit Sub
            End If
            FillDetail()
        End Sub

        Private Sub ErrorCode2Msg(ByVal int0ErrMsg As String)
            lblErrorMsg.Visible = IIf(Trim(int0ErrMsg) = "", False, True)
            lblErrorMsg.Text = Trim(int0ErrMsg)
        End Sub

        Private Function SaveItemList() As Boolean
            Dim i As Integer
            Dim strQry, sNewID As String

            For i = 0 To dtItemList.Rows.Count - 1
                If dtItemList.Rows(i).Item("recDirty") < 1 Then Continue For

                If Trim(dtItemList.Rows(i).Item("pRowID")).Substring(0, 3) = "New" Then
                    If dtItemList.Rows(i).Item("IsSelected") < 1 Then Continue For

                    sNewID = CommonFxn.GenerateNewID("RequisitionDtl")

                    strQry = "Insert into RequisitionDtl (pRowID, LocID, RequisitionHdrID, ItemID, Type, " & _
                        "  Color, Size, Material, Qty, recUser, recAddUser) " & _
                        " Values( " & _
                        " '" & sNewID & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowID & "'," & _
                        " '" & dtItemList.Rows(i).Item("ItemID") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Type") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Color") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Size") & "', " & _
                        " '" & dtItemList.Rows(i).Item("Material") & "', " & _
                        " " & dtItemList.Rows(i).Item("Qty") & ", " & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "' " & _
                        " )"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Item List")
                        Return False
                    End If


                    If Not SaveReference(Trim(dtItemList.Rows(i).Item("pRowID")), sNewID) Then
                        Return False
                    End If

                Else
                    If dtItemList.Rows(i).Item("IsSelected") = 1 Then
                        strQry = "Update RequisitionDtl Set " & _
                            " Size = '" & dtItemList.Rows(i).Item("Size") & "', " & _
                            " Color = '" & dtItemList.Rows(i).Item("Color") & "', " & _
                            " Material = '" & dtItemList.Rows(i).Item("Material") & "', " & _
                            " Qty = " & dtItemList.Rows(i).Item("Qty") & ", " & _
                            " ItemID = '" & dtItemList.Rows(i).Item("ItemID") & "', " & _
                            " Type = '" & dtItemList.Rows(i).Item("Type") & "', " & _
                            " recEnable=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(dtItemList.Rows(i).Item("pRowID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Item List ")
                            Return False
                        End If

                        If Not SaveReference(Trim(dtItemList.Rows(i).Item("pRowID")), Trim(dtItemList.Rows(i).Item("pRowID"))) Then
                            Return False
                        End If
                    Else
                        strQry = "Delete RequisitionDtl_Reference " & vbNewLine & _
                            " Where RequisitionDtlID =  '" & Trim(dtItemList.Rows(i).Item("pRowID")) & "' " & vbNewLine & _
                            " " & _
                            " Delete RequisitionDtl " & vbNewLine & _
                            " Where pRowID = '" & Trim(dtItemList.Rows(i).Item("pRowID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Item")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function SaveReference(ByVal jsItemID As String, ByVal dbItemID As String) As Boolean
            Dim i As Integer
            Dim strQry As String
            Dim dr() As DataRow
            dr = dtRef.Select("RequisitionDtlID = '" & jsItemID & "'")
            For i = 0 To dr.Length - 1
                If dr(i).Item("recDirty") < 1 Then Continue For

                If Trim(dr(i).Item("pRowID")) = "" Then
                    If dr(i).Item("IsSelected") < 1 Then Continue For

                    strQry = "Insert into RequisitionDtl_Reference (pRowID, LocID, RequisitionDtlID, POID, Qty, recUser, recAddUser) " & vbNewLine & _
                        " Values( " & vbNewLine & _
                        " '" & CommonFxn.GenerateNewID("RequisitionDtl_Reference") & "', " & vbNewLine & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & vbNewLine & _
                        " '" & dbItemID & "'," & vbNewLine & _
                        " '" & dr(i).Item("POID") & "', " & vbNewLine & _
                        " '" & dr(i).Item("Qty") & "', " & vbNewLine & _
                        " '" & CommonFxn.User.ID & "', " & vbNewLine & _
                        " '" & CommonFxn.User.ID & "' " & vbNewLine & _
                        " )"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Reference")
                        Return False
                    End If
                Else
                    If dr(i).Item("IsSelected") = 1 Then
                        strQry = "Update RequisitionDtl_Reference Set " & _
                            " Qty = " & dr(i).Item("Qty") & ", " & _
                            " recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(dr(i).Item("pRowID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Reference ")
                            Return False
                        End If
                    Else
                        strQry = "Delete RequisitionDtl_Reference " & vbNewLine & _
                            " Where pRowID =  '" & Trim(dr(i).Item("pRowID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Reference")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function GetItemList() As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = Trim(Request("hdRequisition_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                dr = dtItemList.Select("pRowID = '" & Trim(arrVal(0)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtItemList.NewRow()
                    Ndr("pRowID") = Trim(arrVal(0))
                    Ndr("ItemID") = Trim(arrVal(1))
                    Ndr("Color") = Trim(arrVal(2))
                    Ndr("Material") = arrVal(3)
                    Ndr("Size") = arrVal(4)
                    Ndr("Qty") = Val(arrVal(5))
                    GetRefList(arrVal(6))
                    Ndr("IsSelected") = Val(arrVal(7))
                    Ndr("ItemDescr") = Trim(arrVal(8))
                    Ndr("Type") = Trim(arrVal(9))
                    Ndr("recDirty") = 1
                    dtItemList.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("ItemID") = Trim(arrVal(1))
                    dr(0).Item("Color") = Trim(arrVal(2))
                    dr(0).Item("Material") = arrVal(3)
                    dr(0).Item("Size") = arrVal(4)
                    dr(0).Item("Qty") = Val(arrVal(5))
                    GetRefList(arrVal(6))
                    dr(0).Item("IsSelected") = Val(arrVal(7))
                    dr(0).Item("ItemDescr") = Trim(arrVal(8))
                    dr(0).Item("Type") = Trim(arrVal(9))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function

        Private Function GetRefList(ByVal data As String) As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = data
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "^")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                dr = dtRef.Select("pRowID = '" & Trim(arrVal(0)) & "'")
                If Trim(arrVal(0)) = "" Then
                    Ndr = dtRef.NewRow()
                    Ndr("pRowID") = Trim(arrVal(0))
                    Ndr("POID") = Trim(arrVal(1))
                    Ndr("Qty") = Trim(arrVal(3))
                    Ndr("IsSelected") = Val(arrVal(2))
                    Ndr("RequisitionDtlID") = arrVal(4)
                    Ndr("recDirty") = 1
                    dtRef.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("pRowID") = Trim(arrVal(0))
                    dr(0).Item("POID") = Trim(arrVal(1))
                    dr(0).Item("Qty") = Val(arrVal(3))
                    dr(0).Item("IsSelected") = Val(arrVal(2))
                    dr(0).Item("RequisitionDtlID") = arrVal(4)
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
#End Region

        Private Sub BuildDocMenu()
           

            Dim strSql, strWhere As String
            ' --- Reload If Single Option -------------------
            If DataSet.Tables(0).Rows.Count = 2 Then
                strSql = "Select Convert(int, Substring(opt.OptionID,7,3)) As id, Convert(int, null) As Parent_ID, " & _
                    " Title = (Case lTrim(rTrim(opt.MoreDetails)) When '' Then lTrim(rTrim(opt.OptionName)) Else lTrim(rTrim(opt.MoreDetails)) End), " & _
                    " 'javascript:PrintDOC('''+opt.Param+''','+Str(opt.OpenMode,1)+',''INV'')' As URL, " & _
                    " Convert(varchar(255), '') As Image, 0 As Sequence " & _
                    " From OptionTable opt " & _
                    " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' And ur.OptionID = opt.OptionID " & _
                    " Where opt.ParentID Like '900081000' And opt.Applicability = 'F' " & strWhere & " " & _
                    " Order by ID "
                DataSet = CommonFxn.GetData(strSql)
            End If
        End Sub

#Region " Client Side Script "
        Protected Function BuildClientSideScript_ItemList() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("RequisitionJS", "Scripts/Requisition.js")
            strSomeScript &= "Requisition_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------   
            Dim dr() As DataRow
            Dim i As Int32
            For iLoop = 0 To dtItemList.Rows.Count - 1

                strSomeScript &= "Requisition_addItem( " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtItemList.Rows(iLoop).Item("ItemDescr")), "'", "&#39;") & "', " _
                    & " " & Val(dtItemList.Rows(iLoop).Item("Qty")) & ", " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Material")) & "', " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Size")) & "', " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Color")) & "', " _
                    & " 1, " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("ItemID")) & "', " _
                    & " '" & Trim(dtItemList.Rows(iLoop).Item("Type")) & "' " _
                    & " );" & vbNewLine

                dr = dtRef.Select("RequisitionDtlID = '" & Trim(dtItemList.Rows(iLoop).Item("pRowID")) & "'")
                For i = 0 To dr.Length - 1

                    strSomeScript &= "Reference_addItem( " _
                        & " " & iLoop + 1 & ", " _
                        & " '" & Trim(dr(i).Item("pRowID")) & "', " _
                        & " '" & Trim(dr(i).Item("RequisitionDtlID")) & "', " _
                        & " '" & Trim(dr(i).Item("BuyerPONo")) & "', " _
                        & " " & Val(dr(i).Item("Qty")) & ", " _
                        & " 1 " _
                        & " );" & vbNewLine
                Next
            Next

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Requisition_SetIndex(Requisition_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.RequisitionEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('REQUISITIONENTRY', RequisitionEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ----- Load Combo Arrays -----------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False))

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------          

            '' ---- Raw Material List -------------------------------------
            sbScript.Append(BuildClientSideScript_ItemList())

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append(" function callsubmit() { " & vbNewLine)
            sbScript.Append("   if(GetObjectByID('hdpRowID') == null) return false;" & vbNewLine)
            sbScript.Append("   var str='', i; " & vbNewLine)

            If CommonFxn.CodeGenerationLogic.IsFeedable("94") Then
                sbScript.Append("   if(IsBlank(GetValueByID('ReqNo'))){ " & vbNewLine)
                sbScript.Append("       alert('Please Enter Requisition No.'); " & vbNewLine)
                sbScript.Append("       SetAttributeByID('ReqNo','','focus'); " & vbNewLine)
                sbScript.Append("       return false; " & vbNewLine)
                sbScript.Append("   } " & vbNewLine)
            End If
            sbScript.Append("   if(!ItemList_Save()) return false; " & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intAction = 1 Then
                sbScript.Append("   if (GetParentObjectByID('btnPageGo') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnPageGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight-20, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class
End Namespace