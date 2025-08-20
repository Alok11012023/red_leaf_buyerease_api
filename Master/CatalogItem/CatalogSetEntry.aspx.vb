Namespace BuyerEaseBH
    Partial Class ItemSetEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds, dsAsso, dsProd As DataSet
        Public dtHdr, dtMatrix As DataTable
        Public strProdID, strpRowID, strOptionID As String
        Public intDtFormat, intMode, intSaveSuccess As Integer
        Public arr(), strAuditLog As String
        Dim blnMatrixDirty, blnItemDirty As Boolean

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
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))
            strProdID = Trim(Request("ProdID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Trim(Request("hdStyleRowID")) <> "" Then strpRowID = Trim(Request("hdStyleRowID"))

            ' If Not ' Then 'Response.Redirect(CommonFxn.GErrorPage)
            LoadData()
            Me.Title = "Product line Development"
        End Sub
        Private Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
            ' Associate Count 
            'intAssociate21Count = FrontObject.GetAssociateCount(strCommunityID, "21")
            'intAssociate51Count = FrontObject.GetAssociateCount(strCommunityID, "51")

            '' Get Default Buyer
            'If Trim(CommonFxn.User.ContactID) <> "" And CommonFxn.User.UserPreferences.Item("ContactType") = "21" Then
            '    strBuyerString = CommonFxn.User.UserPreferences.Item("ContactTypeName") & "~" & CommonFxn.User.UserPreferences.Item("ContactType")
            'Else
            '    strBuyerString = FrontObject.RetrieveInfo("AssoAddress", "AssoID = '" & strCommunityID & "' And AddrType = '21'", "Top 1 ISNULL(DisplayName,'') +'~'+ ISNULL(pRowID,'')")
            'End If
            'If Trim(strBuyerString) = "" Then strBuyerString = "~"

            'If Trim(CommonFxn.User.ContactID) <> "" And CommonFxn.User.UserPreferences.Item("ContactType") = "51" Then
            '    strVendorString = CommonFxn.User.UserPreferences.Item("ContactTypeName") & "~" & CommonFxn.User.UserPreferences.Item("ContactType")
            'Else
            '    strVendorString = FrontObject.RetrieveInfo("AssoAddress", "AssoID = '" & strCommunityID & "' And AddrType = '51'", "Top 1 ISNULL(DisplayName,'') +'~'+ ISNULL(pRowID,'')")
            'End If
            'If Trim(strVendorString) = "" Then strVendorString = "~"
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Sub CheckUser()
            Dim blnCanMake, blnCanApprove As Boolean

            blnCanMake = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")   '''Add
            blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")  '  Approve

            If intMode <> 1 Then
                If dtHdr.Rows(0).Item("Status") = 3 Then
                    intMode = 0
                Else
                    intMode = IIf(blnCanMake, 2, 0)
                End If
            Else
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then
                    Response.Redirect(CommonFxn.GLogin)
                End If
            End If

            If blnCanApprove And dtHdr.Rows.Count > 0 Then

                btnUpdate.Visible = intMode <> 0 And dtHdr.Rows(0).Item("Status") = 0 Or dtHdr.Rows(0).Item("Status") = 1 Or dtHdr.Rows(0).Item("Status") = 2
                btnApprove.Visible = blnCanApprove And dtHdr.Rows(0).Item("Status") = 1
                btnRework.Visible = blnCanApprove And dtHdr.Rows(0).Item("Status") = 3
                If Not btnRework.Visible And Not btnApprove.Visible Then
                    btnUpdate.Visible = True
                End If
                btnApprove.Visible = blnCanApprove And dtHdr.Rows(0).Item("Status") = 1
                btnRework.Visible = blnCanApprove And dtHdr.Rows(0).Item("Status") = 3
            Else
                btnUpdate.Visible = True
                btnApprove.Visible = False
                btnRework.Visible = False
            End If
        End Sub
        Private Function LoadData() As Boolean
            Dim strQry As String
            Dim drStyle As DataRow

            If Trim(strProdID) = "" Then Return False

            ' -- Load Style Header ------------------------------------------- 
            strQry = "Select Itm.pRowID, IsNulL(Itm.ItemNo,'') As ItemNo, Itm.FabType, " & _
                " IsNull(Itm.SubCatgID, '') As SubCatgID, ISNull(Itm.ProdID, '') As ProdID, " & _
                " ISNull(Itm.CatgID,'') As CatgID, IsNull(Itm.ItemDescr, '') As ItemDescr, IsNull(Itm.Qty, 0) As Qty, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, Itm.recDirty, Itm.recEnable, IsNull(Itm.Status,0) As Status " & _
                " From ItemMst Itm" & _
                " Left outer join UserMaster um On um.pUserID = Itm.recUser " & _
                " Where Itm.pRowID = '" & strpRowID & "'"
            ' ----------------------------------------------------------------
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("ItemNo") = ""
                drStyle("ItemDescr") = ""
                drStyle("ProdID") = ""
                drStyle("CatgID") = ""
                drStyle("SubCatgID") = ""
                drStyle("Qty") = 0
                drStyle("Status") = 0
                drStyle("recDt") = Now.Date
                drStyle("recAddDt") = Now.Date
                drStyle("recUserName") = CommonFxn.User.Name
                dtHdr.Rows.Add(drStyle)
            Else
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            ' ===========================================================================================================

            ' == Load Combo =============================================================================================
            If Not IsPostBack Then
                strQry = "Select GenP.ChrVal3, GenP.NumVal1, ISNull(GenP.MainDescr,'')  As Product " & _
                        " From GenMst GenP " & _
                        " Where GenP.GenID = '035' And GenP.pGenRowID = '" & Trim(strProdID) & "'"
                dsAsso = CommonFxn.GetData(strQry)
                If dsAsso.Tables(0).Rows.Count > 0 Then
                    strQry = "Select GenC.pGenRowID As CatgID, ISNull(GenC.MainDescr,'') As Category, " & _
                            " GenSC.pGenRowID As SubCatgID, ISNulL(GenSC.MainDescr,'') As SubCategory " & _
                            " From GenMst GenC " & _
                            " Left Join GenMst GenSC On GenSC.ChrVal1 = GenC.pGenRowID And GenSC.GenID = '020'" & _
                            " Where GenSC.pGenRowID = '" & Trim(dsAsso.Tables(0).Rows(0).Item("ChrVal3")) & "'"
                    dsAsso = CommonFxn.GetData(strQry)
                End If

                FrontObject.FillGenDef(cboCatg, "015", "", "", "[not selected]")
                FrontObject.FillGenDef(cboSCatg, "020", "", "", "[not selected]")

                If intMode = 1 Then
                    If Not IsNothing(cboCatg.Items.FindByValue(dsAsso.Tables(0).Rows(0).Item("CatgID"))) Then
                        cboCatg.Items.FindByValue(dsAsso.Tables(0).Rows(0).Item("CatgID")).Selected = True
                    End If
                    If Not IsNothing(cboSCatg.Items.FindByValue(dsAsso.Tables(0).Rows(0).Item("SubCatgID"))) Then
                        cboSCatg.Items.FindByValue(dsAsso.Tables(0).Rows(0).Item("SubCatgID")).Selected = True
                    End If
                    'FrontObject.FindDropDown(cboCatg, dsAsso.Tables(0).Rows(0).Item("Category"))
                    'FrontObject.FindDropDown(cboSCatg, dsAsso.Tables(0).Rows(0).Item("SubCategory"))
                Else
                    FrontObject.FindDropDown(cboCatg, dtHdr.Rows(0).Item("CatgID"))
                    FrontObject.FindDropDown(cboSCatg, dtHdr.Rows(0).Item("SubCatgID"))
                End If
            End If

            ' ===========================================================================================================
            strQry = "Select Itmmat.pRowID, It.ItemNo,  " _
                        & " It.CatgID, It.SubCatgID, It.ProdID,  " _
                        & " Isnull(gdProductCategory.MainDescr,'') as CatgDescr, " _
                        & " Isnull(gdSubCategory.MainDescr,'') As SubCategory, " _
                        & " Isnull(gdProduct.MainDescr,'') As Product, " _
                        & " Itmmat.ItemId, Itmmat.Qty, It.recDirty, 0 as RemoveFlag   " _
                        & " From ItemSetMatrix Itmmat 	  " _
                        & " Left Join Itemmst item on Item.prowid=Itmmat.ItemMstId " _
                        & " Left Join Itemmst it on It.prowid=Itmmat.Itemid " _
                        & " Left join gdProductCategory gdProductCategory On gdProductCategory.pGenRowID=It.CatgID  " _
                        & " Left join gdSubCategory gdSubCategory On gdSubCategory.pGenRowID=It.SubCatgID 	  " _
                        & " Left join gdProduct gdProduct On gdProduct.pGenRowID=It.ProdID	 " _
                        & " Where Itmmat.ItemMstId='" & strpRowID & "'"

            ds = CommonFxn.GetData(strQry)
            dtMatrix = ds.Tables(0)
            strQry = "Select pGenRowID, MainDescr From GenMst Where pGenRowID = '" & Trim(strProdID) & "'"
            dsProd = CommonFxn.GetData(strQry)

            CheckUser()
            ' == Check User Rights ======================================================================================
            'If intMode = 1 Then
            '    If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
            'Else
            '    intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            'End If

            cboCatg.Enabled = False
            cboSCatg.Enabled = False
            'btnUpdate.Visible = intMode <> 0
            ' ===========================================================================================================

            Return True
        End Function
#End Region
        Private Sub GetItemMatix()
            Dim i As Integer
            Dim drTemp(), Ndr As DataRow
            Dim arrItemId(), arrQty(), arrprowid(), arrRemove() As String
            Dim ds As DataSet
            Dim strQry As String

            arrItemId = Request.Form.GetValues("hdid")
            arrQty = Request.Form.GetValues("txtQty")
            arrprowid = Request.Form.GetValues("hdprowid")
            arrRemove = Request.Form.GetValues("chkRemove")

            If IsNothing(arrItemId) Then Exit Sub
            For i = 0 To arrItemId.Length - 1
                drTemp = dtMatrix.Select("prowid='" & arrprowid(i) & "'")
                strQry = "Select It.pRowID, It.ItemNo,  " _
                         & " It.CatgID, It.SubCatgID, It.ProdID,  " _
                         & " Isnull(gdProductCategory.MainDescr,'') as CatgDescr, " _
                         & " Isnull(gdSubCategory.MainDescr,'') As SubCategory, " _
                         & " Isnull(gdProduct.MainDescr,'') As Product, " _
                         & " It.recDirty " _
                         & " From Itemmst It " _
                         & " Left join gdProductCategory gdProductCategory On gdProductCategory.pGenRowID=It.CatgID  " _
                         & " Left join gdSubCategory gdSubCategory On gdSubCategory.pGenRowID=It.SubCatgID 	  " _
                         & " Left join gdProduct gdProduct On gdProduct.pGenRowID=It.ProdID	 " _
                         & " Where It.pRowID='" & strpRowID & "'"

                ds = CommonFxn.GetData(strQry)
                If i = 0 Then
                    blnItemDirty = GetOneValuesToOneField("CatgID", ds.Tables(0).Rows(0).Item("CatgID"), blnItemDirty)
                    blnItemDirty = GetOneValuesToOneField("SubCatgID", ds.Tables(0).Rows(0).Item("SubCatgID"), blnItemDirty)
                    blnItemDirty = GetOneValuesToOneField("ProdID", ds.Tables(0).Rows(0).Item("ProdID"), blnItemDirty)
                End If



                If drTemp.Length = 0 Then
                    Ndr = dtMatrix.NewRow
                    Ndr.Item("ItemNo") = ds.Tables(0).Rows(0).Item("ItemNo")
                    Ndr.Item("CatgID") = ds.Tables(0).Rows(0).Item("CatgID")
                    Ndr.Item("SubCatgID") = ds.Tables(0).Rows(0).Item("SubCatgID")
                    Ndr.Item("ProdID") = ds.Tables(0).Rows(0).Item("ProdID")
                    Ndr.Item("ItemID") = arrItemId(i)
                    Ndr.Item("Qty") = Val(arrQty(i))
                    Ndr.Item("recDirty") = 1
                    Ndr.Item("RemoveFlag") = 0
                    dtMatrix.Rows.Add(Ndr)
                    blnMatrixDirty = True
                Else
                    If Trim(drTemp(0).Item("ItemId")) <> arrItemId(i) Then
                        drTemp(0).Item("ItemId") = arrItemId(i)
                        drTemp(0).Item("recDirty") = 1
                        blnMatrixDirty = True
                    End If
                    If drTemp(0).Item("Qty") <> Val(arrQty(i)) Then
                        drTemp(0).Item("Qty") = Val(arrQty(i))
                        drTemp(0).Item("recDirty") = 1
                        blnMatrixDirty = True
                    End If
                End If
                dtMatrix.AcceptChanges()
            Next
            If Not IsNothing(arrRemove) Then
                For i = 0 To arrRemove.Length - 1
                    drTemp = dtMatrix.Select("prowid='" & arrRemove(i) & "'")
                    If drTemp.Length > 0 Then
                        drTemp(0).Item("RemoveFlag") = 1
                        dtMatrix.AcceptChanges()
                        blnMatrixDirty = True
                    End If
                Next
            End If
        End Sub
#Region " Save Data "
        Private Sub BtnApprove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApprove.ServerClick
            Dim intloop As Integer
            Dim strQry As String

            'GetIndentDetails(strpRowID)

            ' ---------------- Update Approve Status Requisition ---------------------------------
            If BtnApprove.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate ItemMst " & _
                        " Set Status = 3 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "ItemMst Status Updation", "Requisition Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
            'CommonFxn.getDatatoConsolidate("IN", strpRowID)
        End Sub
        Private Sub BtnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            Dim strQry As String

            If btnRework.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate ItemMst" & _
                    " Set Status = 2 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "ItemMst Status Updation", "Requisition Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
        End Sub
        Private Function SaveItemMatix() As Boolean
            Dim i As Integer
            Dim Qry, strNewDtlRowID, strOldDtlRowID As String

            For i = 0 To dtMatrix.Rows.Count - 1
                strNewDtlRowID = ""
                If dtMatrix.Rows(i).Item("recDirty") = 1 Then
                    Qry = " Select pRowID From ItemSetMatrix " & _
                        " Where pRowID='" & dtMatrix.Rows(i).Item("pRowID") & "' "
                    ds = CommonFxn.GetData(Qry)
                    If ds.Tables(0).Rows.Count = 0 Then
                        If dtMatrix.Rows(i).Item("RemoveFlag") < 1 Then
                            If strNewDtlRowID = "" Then
                                strNewDtlRowID = CommonFxn.GenerateNewID("ItemSetMatrix")
                            Else
                                strNewDtlRowID = CommonFxn.ApplicationValues.Item("Location") & Format(Val(Mid(strNewDtlRowID, 3)) + 1, "00000000")
                            End If

                            Qry = " Insert into ItemSetMatrix " & _
                                " (pRowID, LocID, ItemMstID,ItemID, Qty, recDirty, recEnable, recUser) " & _
                                " Values " & _
                                " ('" & strNewDtlRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                " '" & strpRowID & "', " & _
                                " " & IIf(Trim(dtMatrix.Rows(i).Item("ItemID")) = "", "Null", "'" & dtMatrix.Rows(i).Item("ItemID") & "'") & ", " & _
                                " " & IIf(Trim(dtMatrix.Rows(i).Item("Qty")) = 0, "0", " " & dtMatrix.Rows(i).Item("Qty") & " ") & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "')"
                            If CommonFxn.ExecuteQuery(Qry, strNewDtlRowID, "Insertion of Item Matrix", "Item Matrix") < 0 Then
                                CommonFxn.ExecuteQuery("RollBack Tran")
                                ErrorCode2Msg(-22)
                                Return False
                            End If
                        End If
                    Else
                        strOldDtlRowID = dtMatrix.Rows(i).Item("pRowID")
                        If dtMatrix.Rows(i).Item("RemoveFlag") < 1 Then
                            Qry = " Update ItemSetMatrix" & _
                                " Set ItemID=" & IIf(Trim(dtMatrix.Rows(i).Item("ItemID")) = "", "Null", "'" & dtMatrix.Rows(i).Item("ItemID") & "'") & ", " & _
                                " Qty=" & IIf(Trim(dtMatrix.Rows(i).Item("Qty")) = 0, "0", " " & dtMatrix.Rows(i).Item("Qty") & " ") & ", " & _
                                " RecDirty=1, recDate=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                                " Where pRowID = '" & strOldDtlRowID & "' and ItemMstID = '" & strpRowID & "' "
                        Else
                            Qry = " Delete ItemSetMatrix " & _
                                " Where pRowID = '" & strOldDtlRowID & "' "
                        End If
                        If CommonFxn.ExecuteQuery(Qry, strOldDtlRowID, "Updation of Item Matrix ", "Item Matrix") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg(-22)
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strColorPK As String
            Dim blnHdrDirty As Boolean
            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = GetStyleHeader()
            ' ------------------------------------------------------------

            ' -- Server side validations --------------------------------
            strColorPK = "pRowID <> '" & strpRowID & "' " & _
                         "And ItemNo = '" & Replace(dtHdr.Rows(0).Item("ItemNo"), "'", "''") & "' "
            strColorPK = FrontObject.RetrieveInfo("ItemMst", strColorPK, "ItemNo")
            If Trim(strColorPK) <> "" Then
                ErrorCode2Msg("Item Number is already in use!")
                Exit Sub
            Else
                ErrorCode2Msg("")
            End If
            ' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If blnHdrDirty Then         ' Save Header Information
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("ItemMst")

                    'Inserting the Data
                    strQry = "Insert into ItemMst (pRowID, LocID, FabType, ItemNo, CatgID, SubCatgID, ProdID, ItemDescr,  Status, " & _
                        " recDirty, recEnable, recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', 8 , " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("ItemNo")), "'", "''") & "',  " & _
                        " " & IIf(dtHdr.Rows(0).Item("CatgID") = "", "NULL", "'" & dtHdr.Rows(0).Item("CatgID") & "'") & ", " & _
                        " " & IIf(dtHdr.Rows(0).Item("SubCatgID") = "", "NULL", "'" & dtHdr.Rows(0).Item("SubCatgID") & "'") & ", " & _
                        " '" & Trim(strProdID) & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', 1, " & _
                        " 1,1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of Item Master", "ItemMSt") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert Item Master record!")
                        Exit Sub
                    End If
                Else
                    strQry = "Update ItemMSt set ItemNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemNo")), "'", "''") & "', " & _
                        " ItemDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                        " SubCatgID = " & IIf(Trim(dtHdr.Rows(0).Item("SubCatgID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("SubCatgID") & "'") & ", " & _
                        " CatgID= " & IIf(Trim(dtHdr.Rows(0).Item("CatgID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("CatgID") & "'") & ", " & _
                        " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                        " Status= " & IIf(Val(dtHdr.Rows(0).Item("Status")) = 2, 1, Val(dtHdr.Rows(0).Item("Status"))) & " " & _
                        " Where pRowID = '" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Item Master", "ItemMaster") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not update Item Master record!")
                        Exit Sub
                    End If
                End If
            End If
            ' ------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            If intMode <> 0 Then
                GetItemMatix()
                If Not SaveItemMatix() Then Exit Sub
            End If

            If Not LoadData() Then
                intSaveSuccess = 7
            Else
                intSaveSuccess = 1
            End If
        End Sub
        Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            strpRowID = ""
            intMode = 1
            btnUpdate_ServerClick(sender, e)
            If intSaveSuccess = 1 Then
                intMode = 0
                'intAction = 0
                LoadData()
            End If
        End Sub
        Private Function ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Function
#End Region

#Region " Get Data "
        Private Function GetStyleHeader() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("ItemNo", Trim(Request("txtItemNo")), blnDirty)
            blnDirty = GetOneValuesToOneField("ItemDescr", Trim(Request("txtStyleDescr")), blnDirty)

            blnDirty = GetOneValuesToOneField("CatgID", cboCatg.SelectedValue, blnDirty)
            blnDirty = GetOneValuesToOneField("SubCatgID", cboSCatg.SelectedValue, blnDirty)

            Return blnDirty
            ' --------------------------------------------------------------------
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If Trim(dtHdr.Rows(0).Item(strFieldName)) <> Trim(strObjectValue) Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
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
            sbScript.Append(" InitJS('ITEMSETENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
