Namespace BuyerEaseBH


    Partial Class PreviousStock
        Inherits System.Web.UI.Page

        Protected WithEvents cboSearchFld As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public dr(), dr1() As DataRow
        Public dtHdr As DataTable
        Public strMRPRefDesc, strActivityID, strActivityIDfilter, strItemIDfilter As String
        Dim DtDistinct_PO, DtDistinct_VPO As DataTable
        Public HelpButtonOnSelction, SerachArray(), VendorID, VPO_RowID As String


        Public strFilterString, strFilterArray(), strVendorID_F, strActivity_F, strItem_F, strMaterial_F, strMRP_F, strHelpType, sMaterialID, sColorID, sWidth As String
        Public intPageSize, intSelectedPage, intTotalPages, intdtFormat, intType, FieldIndex As Integer
        Public strProductID, strItemDescr, strItemID, strFilterVal, strFrmState, strCallingRef As String
        Public strRemoveStatus, strOptionID, HelpIdField, HelpTextfield, strParam, strItemType, strActivitySelect, sHDCHID, sTXTCHID, HelpREMQTY, sStoreID, sCompanyID As String
        Public intLoadAll, intproductsel As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(PreviousStock))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strProductID = Request("ProdID")
            intLoadAll = Val(Request("LoadAll"))
            strFrmState = Trim(Request("frmstate"))
            strItemID = Trim(Request("hdItemRowID"))
            intType = Val(Request("Type"))
            strItemType = Trim(Request("ItemType"))
            intproductsel = cboPActivity.SelectedIndex

            'Return Parameters
            HelpButtonOnSelction = Trim(Request("ButtonOnSelction"))

            'Return Parameters


            'Selection Filter
            strHelpType = Trim(Request("HelpType"))
            sMaterialID = Trim(Request("RMATID"))
            sColorID = Trim(Request("COLORID"))
            sWidth = Trim(Request("SIZEID"))
            HelpIdField = Trim(Request("HDID"))
            HelpTextfield = Trim(Request("TXTID"))
            HelpREMQTY = Trim(Request("TXTCHRMQTY"))
            sStoreID = Trim(Request("STOREID"))
            sCompanyID = Trim(Request("COMPANYID"))
            FillFilterData()
            'Selection Filter

            strCallingRef = Trim(Request("CallingRef"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intdtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------
            strMRPRefDesc = "Previous Process Stock"



            If Not Page.IsPostBack Then
                FillComboBox()
            End If



            If Not LoadData() Then
            End If



            Me.Title = strMRPRefDesc
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "

        Private Sub FillFilterData()
           
        End Sub

        Private Sub FillComboBox()
            Dim strSql As String
            Dim intloop As Integer
            'strSql = " SELECT Gen.pGenRowID As MainID, Gen.MainDescr " & _
            '            " FROM GenMSt Gen  " & _
            '            " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' " & _
            '            "       And ur.OptionID = '" & strOptionID & "' " & _
            '            "       And ur.ExtraParam = Gen.pGenRowID "
            'strSql &= " Where GenID = '045'  And Gen.numVal3 = 8  "
            'strSql &= "  Order by Gen.pGenRowID "
            If strHelpType = "VPOPR" Or strHelpType = "STK" Then
                strSql = "  SELECT Convert(char,Gen.numVal3)+'|'+Gen.pGenRowID As MainID, Gen.MainDescr  FROM GenMSt Gen    " & _
                           " Where GenID = '045'  And Gen.numVal3 in ('08','03')    And Gen.recEnable=1  "
                strSql &= "  Order by Gen.NumVal3 desc "
                DataSet = CommonFxn.GetData(strSql)
                cboPActivity.Items.Clear()

                FrontObject.Add2DropDown(cboPActivity, "[Raw Material]", "RM")


                For intloop = 0 To DataSet.Tables(0).Rows.Count - 1
                    FrontObject.Add2DropDown(cboPActivity, DataSet.Tables(0).Rows(intloop).Item("MainDescr"), DataSet.Tables(0).Rows(intloop).Item("MainID"))
                Next
            Else
                FrontObject.Add2DropDown(cboPActivity, "[Supplier]", "SP")
                FrontObject.Add2DropDown(cboPActivity, "[Processor]", "PR")
            End If


            'Select Activity Type
            If Trim(strActivityID) <> "" Then FrontObject.FindDropDown(cboPActivity, Trim(strActivityID))
        End Sub

        Private Function LoadData(Optional ByVal strProcRange As String = "") As Boolean
            Dim strQry, strSql, strSearch, arrVal() As String
            Dim intRemainder As Integer
            Dim arr() As String
            strActivitySelect = cboPActivity.SelectedItem.Value

            strSearch = Trim(txtSearch.Value)
            strQry = "" : strSql = ""
            arr = cboPActivity.SelectedValue.Split("|")
            If strHelpType = "VPOPR" Then
                If cboPActivity.SelectedIndex = 0 Then
                    strQry = "Select *, Isnull(RQty,0) - (Isnull(UsedQty,0) - ISNULL(ReturnedQty,0)) As RemQty From ( "
                    strQry &= "Select Hdr.IIVPONO,Hdr.VendorID,Isnull(Ven.DisplayName,'') As Vendor,Hdr.CompanyID,DTL.pRowID as DTL_RowID,"
                    strQry &= "DTL.ItemID,Isnull(Mst.ItemDescr,'') As ItemDS,Dtl.OrderQty,Sum(Isnull(CPDTL.AcceptedQty,0)) As RQty,0 As IsUsed,  "
                    strQry &= " (Isnull((Select Sum(Isnull(CIAR.Qty,0))  from ChallanPODtl CPDTL "
                    strQry &= " Inner Join ChallanIssueAgainstReceived CIAR on CIAR.ChallanPODtlID_R=CPDTL.pRowID  "
                    strQry &= " Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID "
                    strQry &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= " Where Isnull(CPDTL.VPOItemDtlID,'')=DTL.pRowID And CHdr.TrxType='11'),0)) As UsedQty, "

                    strQry &= " Isnull((Select Sum(Isnull(cDtl_Rt.Qty,0)) " & _
                                   " From ChallanPODtl CPDTL" & _
                                   " Inner Join ChallanIssueAgainstReceived IR On IR.ChallanPODtlID_R = CPDTL.pRowID " & _
                                   " Inner Join ChallanDtl cDtl_I On cDtl_I.pRowID = IR.ChallanDtlID_I " & _
                                   " Inner Join ChallanHdr cHdr_I On cHdr_I.pRowID = cDtl_I.ChallanHdrID " & _
                                   " Inner Join ChallanHdr cHdr_Rt On cHdr_Rt.ChallanRefID = cHdr_I.pRowID And cHdr_Rt.TrxType = '53' And cHdr_Rt.Status = '70' " & _
                                   " Inner Join ChallanDtl cDtl_Rt On cDtl_Rt.ChallanHdrID = cHdr_Rt.pRowID And cDtl_Rt.ItemID = cDtl_I.ItemID " & _
                                   "   And ISNULL(cDtl_Rt.SizeID,'') = ISNULL(cDtl_I.SizeID,'') And ISNULL(cDtl_Rt.ColorID,'') = ISNULL(cDtl_I.ColorID,'') " & _
                                   " Where Isnull(CPDTL.VPOItemDtlID,'') = DTL.pRowID),0) As ReturnedQty, "

                    strQry &= "(Case When dbo.[IsInteger](Ltrim(Rtrim(CDTL.SizeID)))=1 Then Ltrim(Rtrim(CDTL.SizeID)) Else '0' ENd) As SizeForInt, "

                    strQry &= " Isnull(Stuff((Select ', ' + CHdr.ChallanNo from ChallanPODtl CPDTL  "
                    strQry &= " Inner Join ChallanIssueAgainstReceived CIAR on CIAR.ChallanPODtlID_R=CPDTL.pRowID  "
                    strQry &= " Inner Join ChallanDtl CDTL on CDTL.pRowID=CIAR.ChallanDtlID_I "
                    strQry &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= " Where Isnull(CPDTL.VPOItemDtlID,'')=DTL.pRowID /*And CHdr.TrxType='11'*/ For XML Path('')),1,2,''),'') As IssueChallanNo, "

                    strQry &= " ISNULL(store.MainDescr,'') As Store "

                    strQry &= " from VPOItemDtl DTL "
                    strQry &= " Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID "
                    strQry &= "Left Join vwMaterialMst Mst On Mst.pRowID=DTL.ItemID "
                    strQry &= "Left JOIN AssoHeader Ven On Ven.pRowID = Hdr.VendorID "
                    strQry &= "Left Join ChallanPODtl CPDTL on CPDTL.VPOItemDtlID=DTL.pRowID "
                    strQry &= "Left Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID "
                    strQry &= "Left Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID And CHdr.Status='70'  And Hdr.CompanyID='" & sCompanyID & "'  "
                    strQry &= " Left Join GenMst store On store.pGenRowID = CHdr.StoreID "
                    strQry &= " Where  DTL.ItemID='" & sMaterialID & "' And Hdr.VPOTypeID='01' And Isnull(DTL.ColorID,'')='" & sColorID & "'  "
                    '-- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value <> "") Then
                        strQry &= " And "
                        strSearch = Trim(txtSearch.Value)
                        strQry &= " ((Isnull(Hdr.IIVPONO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                             " Or IsNull(Ven.DisplayName,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or Isnull(Mst.ItemNo,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or ISNULL(Mst.ItemDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " ))"
                    End If
                    '-- Quick Search ----------------------------------------
                    strQry &= "Group By Hdr.IIVPONO,Hdr.VendorID,Isnull(Ven.DisplayName,''),Hdr.CompanyID,DTL.pRowID,DTL.ItemID,Isnull(Mst.ItemDescr,''),Dtl.OrderQty,Ltrim(Rtrim(CDTL.SizeID)),ISNULL(store.MainDescr,'') "
                    strQry &= "Having Sum(Isnull(CPDTL.AcceptedQty,0))>0 "
                    strQry &= " ) As T Where /*Isnull(RQty,0)-Isnull(UsedQty,0)>0 And*/ Convert(float,T.SizeForInt)=" & Val(sWidth) & " "

                ElseIf Val(arr(0)) = 3.0 Then   ' (Production Activity) - JWO Process
                    strQry = "Select *,Isnull(AcceptedQty,0) - (Isnull(UsedQty,0)-ISNULL(ReturnedQty,0)) As RemQty From ( "
                    strQry &= "Select IsNull(VHdr.IIVPONO,'') As IIVPONO, VHdr.VendorID, Isnull(Ven.DisplayName,'') As Vendor, VHdr.CompanyID, CHdr.pRowID As HDR_RowID, Isnull(CHdr.ChallanNO,'') As ChallanNO, CHdr.TrxType, CDTL.pRowID As DTL_RowID,"
                    strQry &= "CDTL.ItemID,Isnull(Mst.ItemDescr,'') As ItemDS,Isnull(CDTL.ColorID,'') As ColorID,Isnull(CDTL.SizeID,'') As SizeID,VOut.pRowID As VDTL_RowID,"
                    strQry &= "VIn.pRowID As RM_RowID,Isnull(RMst.ItemDescr,'') As RMaterialDS,VHdr.pActivity As PR_RowID,VHdr.pActivity As ProcessID,ISNULL(gmProc.MainDescr,'') As ProcessDS,Isnull(CPDTL.AcceptedQty,0) As AcceptedQty,Isnull(CPDTL.AcceptedQty,0) As RQty,CPDTL.pRowID As CPO_DTL, "
                    strQry &= " Isnull((Select Sum(Isnull(Qty,0)) from ChallanIssueAgainstReceived Where ChallanPODtlID_R=CPDTL.pRowID),0) As UsedQty, "
                    strQry &= "(Case When dbo.[IsInteger](Ltrim(Rtrim(CDTL.SizeID)))=1 Then Ltrim(Rtrim(CDTL.SizeID)) Else '0' ENd) As SizeForInt, "

                    strQry &= " Isnull(Stuff((Select ', ' + CHdr.ChallanNo from ChallanPODtl CPDTL "
                    strQry &= " Inner Join ChallanIssueAgainstReceived CIAR on CIAR.ChallanPODtlID_R = CPDTL.pRowID "
                    strQry &= " Inner Join ChallanDtl CDTL on CDTL.pRowID=CIAR.ChallanDtlID_I "
                    strQry &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= " Where Isnull(CPDTL.VPOInputItemDtlID,'')=VOut.pRowID /*And CHdr.TrxType='11'*/ For XML Path('')),1,2,''),'') As IssueChallanNo, "

                    '-- Returned Qty --
                    strQry &= " ISNULL((Select SUM(ISNULL(dtl_Rt.AcceptedQty,0)) "
                    strQry &= "     From ChallanIssueAgainstReceived IR "
                    strQry &= "     Inner Join ChallanDtl dtl_I On dtl_I.pRowID = IR.ChallanDtlID_I "
                    strQry &= "     Inner Join ChallanHdr hdr_I On hdr_I.pRowID = dtl_I.ChallanHdrID "
                    strQry &= "     Inner Join ChallanHdr hdr_Rt On hdr_Rt.ChallanRefID = hdr_I.pRowID And hdr_Rt.Status='70' And hdr_Rt.TrxType='54' And hdr_Rt.Numval1=0 /*And hdr_Rt.StoreID = '" & sStoreID & "'*/ "
                    strQry &= "     Inner Join ChallanDtl dtl_Rt On dtl_Rt.ChallanHdrID = hdr_Rt.pRowID And dtl_Rt.ItemID = dtl_I.ItemID And dtl_Rt.SizeID = dtl_I.SizeID And dtl_Rt.ColorID = dtl_I.ColorID "
                    strQry &= "     Where IR.ChallanPODtlID_R=CPDTL.pRowID),0) As ReturnedQty, 0 As IsUsed, "
                    strQry &= " ISNULL(store.MainDescr,'') As Store, ISNULL(VOut.Qty,0) As OrderQty "
                    ' -- Returned Qty --
                    strQry &= " From ChallanDtl CDTL "
                    strQry &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= " Inner Join ChallanPODtl CPDTL on CPDTL.ChallanDtlID=CDTL.pRowID "
                    strQry &= " Inner Join VPOOutputMaterialDtl VOut On VOut.pRowID = CPDTL.VPOInputItemDtlID "
                    strQry &= " Inner Join VPOMRPRef Ref on Ref.pRowID=VOut.VPOMRPRefID "
                    strQry &= " Inner Join VPOHdr VHdr on VHdr.pRowID = Ref.VPOHdrID "
                    strQry &= " Inner Join VPOInputMaterialDtl VIn On VIn.VPOMRPRefID = Ref.pRowID " & _
                        "           And VIn.pRowID in (Select VPOInputItemDtlID From ChallanPODtl po " & _
                        "               Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                        "               Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID And hdr.TrxType = '24' /*And hdr.Status = '70'*/ " & _
                        "               Where po.VPOInputItemDtlID = VIn.pRowID)"
                    strQry &= " Left JOIN AssoHeader Ven On Ven.pRowID = CHdr.VendorID "
                    strQry &= " Left Join ItemMst Mst On Mst.pRowID=CDTL.ItemID "
                    strQry &= " Left Join vwMaterialMst RMst On RMst.pRowID=VIn.MaterialID "
                    strQry &= " Left Join GenMst store On store.pGenRowID = CHdr.StoreID "
                    strQry &= " Left Join GenMst gmProc On gmProc.pGenRowID = VHdr.pActivity And gmProc.GenID = '045' And gmProc.numVal3 = 3 "
                    strQry &= " Where 1=1 /*And CHdr.Status='70'*/  And VHdr.pActivity='" & Trim(arr(1)) & "' And CHdr.TrxType='14'  And CHdr.Numval1=1 /*And CHdr.StoreID='" & sStoreID & "'*/ "

                    '-- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value <> "") Then
                        strQry &= " And "
                        strSearch = Trim(txtSearch.Value)
                        strQry &= " ((Isnull(VHdr.IIVPONO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                             " Or IsNull(Ven.DisplayName,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or Isnull(Mst.ItemDescr,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or ISNULL(CHdr.ChallanNO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " Or ISNULL(gmProc.MainDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " ))"
                    End If
                    '-- Quick Search ----------------------------------------


                    strQry &= " And CDTL.ItemID='" & sMaterialID & "'  And Isnull(CDTL.ColorID,'')='" & sColorID & "' "
                    strQry &= " And Isnull(CDTL.AcceptedQty,0)>0 "
                    strQry &= " ) As T Where 1=1 /*And Isnull(AcceptedQty,0)-Isnull(UsedQty,0)>0 And Convert(float,T.SizeForInt)=" & Val(sWidth) & "*/ "
                Else
                    strQry = "Select *, Isnull(RQty,0) - (Isnull(UsedQty,0)-ISNULL(ReturnedQty,0)) As RemQty From ( "
                    strQry &= "Select Hdr.IIVPONO, Hdr.VendorID, Isnull(Ven.DisplayName,'') As Vendor, Hdr.CompanyID, DTL.pRowID as DTL_RowID, "
                    strQry &= "DTL.ItemID,Isnull(Mst.ItemDescr,'') As ItemDS,Dtl.OrderQty, "
                    strQry &= "RM.RMaterialID,Isnull(RMst.ItemDescr,'') As RMaterialDS,RM.IssueQty, "
                    strQry &= "PR.pRowID As PR_RowID,PR.ProcessID,ISNULL(gmProc.MainDescr,'') As ProcessDS,Sum(Isnull(CPDTL.AcceptedQty,0)) As RQty,0 As IsUsed,  "

                    strQry &= " (Isnull((Select Sum(Isnull(CIAR.Qty,0))  from ChallanPODtl CPDTL  "
                    strQry &= " Inner Join ChallanIssueAgainstReceived CIAR on CIAR.ChallanPODtlID_R=CPDTL.pRowID  "
                    strQry &= " Inner Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID  "
                    strQry &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= " Where Isnull(CPDTL.VPOItemDtlID,'')=DTL.pRowID /*And CHdr.TrxType='11'*/),0)) As UsedQty, "

                    '-- Returned Qty --
                    strQry &= " ISNULL((Select SUM(ISNULL(dtl_Rt.AcceptedQty,0)) "
                    strQry &= " From ChallanIssueAgainstReceived IR "
                    strQry &= " Inner Join ChallanDtl dtl_I On dtl_I.pRowID = IR.ChallanDtlID_I "
                    strQry &= " Inner Join ChallanHdr hdr_I On hdr_I.pRowID = dtl_I.ChallanHdrID "
                    strQry &= " Inner Join ChallanHdr hdr_Rt On hdr_Rt.ChallanRefID = hdr_I.pRowID And hdr_Rt.Status='70' And hdr_Rt.TrxType='53' And hdr_Rt.Numval1=0 /*And hdr_Rt.StoreID = '" & sStoreID & "'*/ "
                    strQry &= " Inner Join ChallanDtl dtl_Rt On dtl_Rt.ChallanHdrID = hdr_Rt.pRowID And dtl_Rt.ItemID = dtl_I.ItemID And dtl_Rt.SizeID = dtl_I.SizeID And dtl_Rt.ColorID = dtl_I.ColorID "
                    strQry &= " Where IR.ChallanPODtlID_R=CPDTL.pRowID),0) As ReturnedQty, "

                    strQry &= " Isnull(Stuff((Select ', ' + CHdr.ChallanNo from ChallanPODtl CPDTL  "
                    strQry &= " Inner Join ChallanIssueAgainstReceived CIAR on CIAR.ChallanPODtlID_R=CPDTL.pRowID  "
                    strQry &= " Inner Join ChallanDtl CDTL on CDTL.pRowID=CIAR.ChallanDtlID_I "
                    strQry &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= " Where Isnull(CPDTL.VPOItemDtlID,'')=DTL.pRowID /*And CHdr.TrxType='11'*/ For XML Path('')),1,2,''),'') As IssueChallanNo, "

                    strQry &= " (Case When dbo.[IsInteger](Ltrim(Rtrim(CDTL.SizeID)))=1 Then Ltrim(Rtrim(CDTL.SizeID)) Else '0' ENd) As SizeForInt, "
                    strQry &= " ISNULL(store.MainDescr,'') As Store"
                    strQry &= " from VPOItemProcess PR "
                    strQry &= " Inner Join VPORawMaterial RM on RM.pRowID=PR.VPORawMatID "
                    strQry &= " Inner Join VPOItemDtl DTL on DTL.pRowID=RM.VPOItemDtlID "

                    strQry &= " Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID "
                    strQry &= " Left Join vwMaterialMst Mst On Mst.pRowID=DTL.ItemID "
                    strQry &= " Left Join vwMaterialMst RMst On RMst.pRowID=RM.RMaterialID  "
                    strQry &= " Left Join GenMst gmProc On gmProc.pGenRowID = PR.ProcessID And gmProc.GenID = '045' And gmProc.numVal3 = 8 "
                    strQry &= " Left JOIN AssoHeader Ven On Ven.pRowID = Hdr.VendorID  "
                    strQry &= " Left Join ChallanPODtl CPDTL on CPDTL.VPOItemDtlID=DTL.pRowID "
                    strQry &= " Left Join ChallanDtl CDTL on CDTL.pRowID=CPDTL.ChallanDtlID "
                    strQry &= " Left Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID And CHdr.Status='70' And Hdr.CompanyID='" & sCompanyID & "' "
                    strQry &= " Left Join GenMst store On store.pGenRowID = CHdr.StoreID "
                    strQry &= " Where  Hdr.VPOTypeID='11' And PR.ProcessID= '" & Trim(arr(1)) & "' And DTL.ItemID='" & sMaterialID & "' And Isnull(DTL.ColorID,'')='" & sColorID & "' "
                    '-- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value <> "") Then
                        strQry &= " And "
                        strSearch = Trim(txtSearch.Value)
                        strQry &= " ((Isnull(Hdr.IIVPONO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                             " Or IsNull(Ven.DisplayName,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or Isnull(Mst.ItemDescr,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or ISNULL(gmProc.MainDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " ))"
                    End If
                    '-- Quick Search ----------------------------------------

                    strQry &= " Group By Hdr.IIVPONO,Hdr.VendorID,Isnull(Ven.DisplayName,''),Hdr.CompanyID,DTL.pRowID,DTL.ItemID,Isnull(Mst.ItemDescr,''),Dtl.OrderQty,CPDTL.pRowID, "
                    strQry &= " RM.RMaterialID,Isnull(RMst.ItemDescr,''),RM.IssueQty,PR.pRowID,PR.ProcessID,ISNULL(gmProc.MainDescr,''),Ltrim(Rtrim(CDTL.SizeID)),ISNULL(store.MainDescr,'')  "
                    strQry &= " Having Sum(Isnull(CPDTL.AcceptedQty,0))> 0 "
                    strQry &= " ) As T Where 1=1 /*Isnull(RQty,0)-Isnull(UsedQty,0)>0 And Convert(float,T.SizeForInt)=" & Val(sWidth) & "*/ "
                End If

                DataSet = CommonFxn.GetData(strQry)

                If IsNothing(DataSet) Then Return False

                dtHdr = DataSet.Tables(0)


                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14

                intRemainder = 0 : intTotalPages = 1
                If dtHdr.Rows.Count > 0 Then intTotalPages = Val(dtHdr.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14

            ElseIf strHelpType = "VPOJW" Then

            ElseIf strHelpType = "STK" Then
                If cboPActivity.SelectedIndex = 0 Then  ' Raw Material (Supplier PO)
                    strQry = "Select *,Isnull(AcceptedQty,0) - (Isnull(RefQty,0) - ISNULL(ReturnedQty,0)) As RemQty From ( "
                    strQry &= "Select CHdr.pRowID As HDR_RowID,VHdr.IIVPONO,CHdr.ChallanNO,CHdr.TrxType,CHdr.CompanyID,CHdr.VendorID,Isnull(Ven.DisplayName,'') As Vendor,CDTL.pRowID As DTL_RowID,"
                    strQry &= "CDTL.ItemID,Isnull(Mst.ItemDescr,'') As ItemDS,Isnull(CDTL.ColorID,'') As ColorID,Isnull(CDTL.SizeID,'') As SizeID,VDTL.pRowID As VDTL_RowID,"
                    strQry &= "Isnull(CPDTL.AcceptedQty,0) As AcceptedQty,CPDTL.pRowID As CPO_DTL, "
                    strQry &= "Isnull((Select Sum(Isnull(Qty,0)) from ChallanIssueAgainstReceived Where ChallanPODtlID_R=CPDTL.pRowID),0) As RefQty, "
                    strQry &= " Isnull((Select Sum(Isnull(cDtl_Rt.Qty,0)) " & _
                                    " From ChallanIssueAgainstReceived IR " & _
                                    " Inner Join ChallanDtl cDtl_I On cDtl_I.pRowID = IR.ChallanDtlID_I " & _
                                    " Inner Join ChallanHdr cHdr_I On cHdr_I.pRowID = cDtl_I.ChallanHdrID " & _
                                    " Inner Join ChallanHdr cHdr_Rt On cHdr_Rt.ChallanRefID = cHdr_I.pRowID And cHdr_Rt.TrxType = '53' And cHdr_Rt.Status = '70' " & _
                                    " Inner Join ChallanDtl cDtl_Rt On cDtl_Rt.ChallanHdrID = cHdr_Rt.pRowID And cDtl_Rt.ItemID = cDtl_I.ItemID " & _
                                    "   And ISNULL(cDtl_Rt.SizeID,'') = ISNULL(cDtl_I.SizeID,'') And ISNULL(cDtl_Rt.ColorID,'') = ISNULL(cDtl_I.ColorID,'') " & _
                                    " Where IR.ChallanPODtlID_R=CPDTL.pRowID),0) As ReturnedQty, "
                    strQry &= "(Case When dbo.[IsInteger](Ltrim(Rtrim(CDTL.SizeID)))=1 Then Ltrim(Rtrim(CDTL.SizeID)) Else '0' ENd) As SizeForInt "
                    strQry &= "from ChallanDtl CDTL "
                    strQry &= "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= "Inner Join ChallanPODtl CPDTL on CPDTL.ChallanDtlID=CDTL.pRowID "
                    strQry &= "Inner Join VPOItemDtl VDTL on VDTL.pRowID=CPDTL.VPOItemDtlID "
                    strQry &= "Inner Join VPOHdr VHdr on VHdr.pRowID=VDTL.VPOHdrID "
                    strQry &= "Left JOIN AssoHeader Ven On Ven.pRowID = CHdr.VendorID "
                    strQry &= "Left Join vwMaterialMst Mst On Mst.pRowID=CDTL.ItemID "
                    strQry &= "Where CHdr.Status='70' And CHdr.TrxType In ('11')  And CHdr.Numval1=0 And CHdr.StoreID='" & sStoreID & "' "

                    '-- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value <> "") Then
                        strQry &= " And "
                        strSearch = Trim(txtSearch.Value)
                        strQry &= " ((Isnull(VHdr.IIVPONO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                             " Or IsNull(Ven.DisplayName,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or Isnull(Mst.ItemDescr,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or ISNULL(CHdr.ChallanNO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " ))"
                    End If
                    '-- Quick Search ----------------------------------------

                    strQry &= " And CDTL.ItemID='" & sMaterialID & "'  And Isnull(CDTL.ColorID,'')='" & sColorID & "'  "
                    strQry &= " ) As T Where  Isnull(AcceptedQty,0) - (Isnull(RefQty,0) - ISNULL(ReturnedQty,0)) > 0 And Convert(float,T.SizeForInt)=" & Val(sWidth) & " "
                ElseIf Val(arr(0)) = 3.0 Then   ' (Production Activity) - JWO Process
                    strQry = "Select *,Isnull(AcceptedQty,0) - (Isnull(RefQty,0) - ISNULL(ReturnedQty,0)) As RemQty From ( "
                    strQry &= "Select CHdr.pRowID As HDR_RowID,IsNull(VHdr.IIVPONO,'') As IIVPONO,Isnull(CHdr.ChallanNO,'') As ChallanNO,CHdr.TrxType,CHdr.CompanyID,CHdr.VendorID,Isnull(Ven.DisplayName,'') As Vendor,CDTL.pRowID As DTL_RowID,"
                    strQry &= "CDTL.ItemID,Isnull(Mst.ItemDescr,'') As ItemDS,Isnull(CDTL.ColorID,'') As ColorID,Isnull(CDTL.SizeID,'') As SizeID,VOut.pRowID As VDTL_RowID,"
                    strQry &= "VIn.pRowID As RM_RowID,Isnull(RMst.ItemDescr,'') As RMaterialDS,VHdr.pActivity As PR_RowID,VHdr.pActivity As ProcessID,ISNULL(gmProc.MainDescr,'') As ProcessDS,Isnull(CPDTL.AcceptedQty,0) As AcceptedQty,CPDTL.pRowID As CPO_DTL, "
                    strQry &= " Isnull((Select Sum(Isnull(Qty,0)) from ChallanIssueAgainstReceived Where ChallanPODtlID_R=CPDTL.pRowID),0) As RefQty, "
                    strQry &= "(Case When dbo.[IsInteger](Ltrim(Rtrim(CDTL.SizeID)))=1 Then Ltrim(Rtrim(CDTL.SizeID)) Else '0' ENd) As SizeForInt, "
                    '-- Returned Qty --
                    strQry &= " ISNULL((Select SUM(ISNULL(dtl_Rt.AcceptedQty,0)) "
                    strQry &= " From ChallanIssueAgainstReceived IR "
                    strQry &= " Inner Join ChallanDtl dtl_I On dtl_I.pRowID = IR.ChallanDtlID_I "
                    strQry &= " Inner Join ChallanHdr hdr_I On hdr_I.pRowID = dtl_I.ChallanHdrID "
                    strQry &= " Inner Join ChallanHdr hdr_Rt On hdr_Rt.ChallanRefID = hdr_I.pRowID And hdr_Rt.Status='70' And hdr_Rt.TrxType='54' And hdr_Rt.Numval1=0 And hdr_Rt.StoreID = '" & sStoreID & "' "
                    strQry &= " Inner Join ChallanDtl dtl_Rt On dtl_Rt.ChallanHdrID = hdr_Rt.pRowID And dtl_Rt.ItemID = dtl_I.ItemID And dtl_Rt.SizeID = dtl_I.SizeID And dtl_Rt.ColorID = dtl_I.ColorID "
                    strQry &= " Where IR.ChallanPODtlID_R=CPDTL.pRowID),0) As ReturnedQty "
                    ' -- Returned Qty --
                    strQry &= "from ChallanDtl CDTL "
                    strQry &= "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= "Inner Join ChallanPODtl CPDTL on CPDTL.ChallanDtlID=CDTL.pRowID "
                    strQry &= "Inner Join VPOOutputMaterialDtl VOut On VOut.pRowID = CPDTL.VPOInputItemDtlID "
                    strQry &= "Inner Join VPOMRPRef Ref on Ref.pRowID=VOut.VPOMRPRefID "
                    strQry &= "Inner Join VPOHdr VHdr on VHdr.pRowID = Ref.VPOHdrID "
                    strQry &= "Inner Join VPOInputMaterialDtl VIn On VIn.VPOMRPRefID = Ref.pRowID " & _
                        "           And VIn.pRowID in (Select VPOInputItemDtlID From ChallanPODtl po " & _
                        "               Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                        "               Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID And hdr.TrxType = '24' And hdr.Status = '70' " & _
                        "               Where po.VPOInputItemDtlID = VIn.pRowID)"
                    strQry &= "Left JOIN AssoHeader Ven On Ven.pRowID = CHdr.VendorID "
                    strQry &= "Left Join ItemMst Mst On Mst.pRowID=CDTL.ItemID "
                    strQry &= "Left Join vwMaterialMst RMst On RMst.pRowID=VIn.MaterialID "
                    strQry &= "Left Join GenMst gmProc On gmProc.pGenRowID = VHdr.pActivity And gmProc.GenID = '045' And gmProc.numVal3 = 3 "
                    strQry &= "Where CHdr.Status='70'  And VHdr.pActivity='" & Trim(arr(1)) & "' And CHdr.TrxType='14'  And CHdr.Numval1=1 And CHdr.StoreID='" & sStoreID & "' "

                    '-- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value <> "") Then
                        strQry &= " And "
                        strSearch = Trim(txtSearch.Value)
                        strQry &= " ((Isnull(VHdr.IIVPONO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                             " Or IsNull(Ven.DisplayName,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or Isnull(Mst.ItemDescr,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or ISNULL(CHdr.ChallanNO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " Or ISNULL(gmProc.MainDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " ))"
                    End If
                    '-- Quick Search ----------------------------------------


                    strQry &= " And CDTL.ItemID='" & sMaterialID & "'  And Isnull(CDTL.ColorID,'')='" & sColorID & "' "
                    strQry &= " And Isnull(CDTL.AcceptedQty,0)>0 "
                    strQry &= " ) As T Where  Isnull(AcceptedQty,0)-Isnull(RefQty,0)>0 And Convert(float,T.SizeForInt)=" & Val(sWidth) & " "
                Else    ' Material Processing (Process Order)
                    strQry = "Select *,Isnull(AcceptedQty,0) - (Isnull(RefQty,0)-ISNULL(ReturnedQty,0)) As RemQty From ( "
                    strQry &= "Select CHdr.pRowID As HDR_RowID,IsNull(VHdr.IIVPONO,'') As IIVPONO,Isnull(CHdr.ChallanNO,'') As ChallanNO,CHdr.TrxType,CHdr.CompanyID,CHdr.VendorID,Isnull(Ven.DisplayName,'') As Vendor,CDTL.pRowID As DTL_RowID,"
                    strQry &= "CDTL.ItemID,Isnull(Mst.ItemDescr,'') As ItemDS,Isnull(CDTL.ColorID,'') As ColorID,Isnull(CDTL.SizeID,'') As SizeID,VDTL.pRowID As VDTL_RowID,"
                    strQry &= "RM.pRowID As RM_RowID,Isnull(RMst.ItemDescr,'') As RMaterialDS,PR.pRowID As PR_RowID,PR.ProcessID,ISNULL(gmProc.MainDescr,'') As ProcessDS,Isnull(CPDTL.AcceptedQty,0) As AcceptedQty,CPDTL.pRowID As CPO_DTL, "
                    strQry &= " Isnull((Select Sum(Isnull(Qty,0)) from ChallanIssueAgainstReceived Where ChallanPODtlID_R=CPDTL.pRowID),0) As RefQty, "
                    strQry &= "(Case When dbo.[IsInteger](Ltrim(Rtrim(CDTL.SizeID)))=1 Then Ltrim(Rtrim(CDTL.SizeID)) Else '0' ENd) As SizeForInt, "
                    '-- Returned Qty --
                    strQry &= " ISNULL((Select SUM(ISNULL(dtl_Rt.AcceptedQty,0)) "
                    strQry &= " From ChallanIssueAgainstReceived IR "
                    strQry &= " Inner Join ChallanDtl dtl_I On dtl_I.pRowID = IR.ChallanDtlID_I "
                    strQry &= " Inner Join ChallanHdr hdr_I On hdr_I.pRowID = dtl_I.ChallanHdrID "
                    strQry &= " Inner Join ChallanHdr hdr_Rt On hdr_Rt.ChallanRefID = hdr_I.pRowID And hdr_Rt.Status='70' And hdr_Rt.TrxType='53' And hdr_Rt.Numval1=0 And hdr_Rt.StoreID = '" & sStoreID & "' "
                    strQry &= " Inner Join ChallanDtl dtl_Rt On dtl_Rt.ChallanHdrID = hdr_Rt.pRowID And dtl_Rt.ItemID = dtl_I.ItemID And dtl_Rt.SizeID = dtl_I.SizeID And dtl_Rt.ColorID = dtl_I.ColorID "
                    strQry &= " Where IR.ChallanPODtlID_R=CPDTL.pRowID),0) As ReturnedQty "
                    ' -- Returned Qty --
                    strQry &= "from ChallanDtl CDTL "
                    strQry &= "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDTL.ChallanHdrID "
                    strQry &= "Inner Join ChallanPODtl CPDTL on CPDTL.ChallanDtlID=CDTL.pRowID "
                    strQry &= "Inner Join VPOItemDtl VDTL on VDTL.pRowID=CPDTL.VPOItemDtlID "
                    strQry &= "Inner Join VPOHdr VHdr on VHdr.pRowID=VDTL.VPOHdrID "
                    strQry &= "Inner Join VPORawMaterial RM on RM.VPOItemDtlID=VDTL.pRowID " & _
                        "           And RM.pRowID in (Select VPOInputItemDtlID From ChallanPODtl po " & _
                        "               Inner Join ChallanDtl dtl On dtl.pRowID = po.ChallanDtlID " & _
                        "               Inner Join ChallanHdr hdr On hdr.pRowID = dtl.ChallanHdrID And hdr.TrxType = '23' And hdr.Status = '70' " & _
                        "               Where po.VPOInputItemDtlID = RM.pRowID)"
                    strQry &= "Inner Join VPOItemProcess PR on PR.VPORawMatID=RM.pRowID "
                    strQry &= "Left JOIN AssoHeader Ven On Ven.pRowID = CHdr.VendorID "
                    strQry &= "Left Join vwMaterialMst Mst On Mst.pRowID=CDTL.ItemID "
                    strQry &= "Left Join vwMaterialMst RMst On RMst.pRowID=RM.RMaterialID "
                    strQry &= "Left Join GenMst gmProc On gmProc.pGenRowID = PR.ProcessID And gmProc.GenID = '045' And gmProc.numVal3 = 8 "
                    strQry &= "Where CHdr.Status='70'  And PR.ProcessID='" & Trim(arr(1)) & "' And CHdr.TrxType='13'  And CHdr.Numval1=0 And CHdr.StoreID='" & sStoreID & "' "

                    '-- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value <> "") Then
                        strQry &= " And "
                        strSearch = Trim(txtSearch.Value)
                        strQry &= " ((Isnull(VHdr.IIVPONO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                             " Or IsNull(Ven.DisplayName,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or Isnull(Mst.ItemDescr,'') like '%" & Replace((Trim(strSearch)), "'", "''") & "%' " & _
                            " Or ISNULL(CHdr.ChallanNO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " Or ISNULL(gmProc.MainDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                            " ))"
                    End If
                    '-- Quick Search ----------------------------------------


                    strQry &= " And CDTL.ItemID='" & sMaterialID & "'  And Isnull(CDTL.ColorID,'')='" & sColorID & "' "
                    strQry &= " And Isnull(CDTL.AcceptedQty,0)>0 "
                    strQry &= " ) As T Where  Isnull(AcceptedQty,0) - Isnull(RefQty,0) + ISNULL(ReturnedQty,0) > 0 And Convert(float,T.SizeForInt)=" & Val(sWidth) & " "
                End If

                DataSet = CommonFxn.GetData(strQry)

                If IsNothing(DataSet) Then Return False

                dtHdr = DataSet.Tables(0)
                If cboPActivity.SelectedIndex > 0 Then
                    DtDistinct_PO = dtHdr.DefaultView.ToTable(True, "HDR_RowID", "IIVPONO", "ChallanNO", "Vendor", "DTL_RowID", "ItemID", "ItemDS", "ColorID", "SizeID", "AcceptedQty", "CPO_DTL", "VDTL_RowID", "RemQty")
                Else
                    DtDistinct_PO = DataSet.Tables(0)
                End If



                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14
                intRemainder = 0 : intTotalPages = 1
                If DtDistinct_PO.Rows.Count > 0 Then intTotalPages = Val(DtDistinct_PO.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14


            End If







            Return True
        End Function

        Public Sub FillGrid()
            Dim intRemainder As Integer
            Dim intLoop, introwSpan, intStartRow, IsSelect, IsBind, iColumn As Integer
            Dim enableDisableStyle, strAnchorString, strSetAnchorString, strLastAdded As String
            IsBind = cboPActivity.SelectedIndex
            strLastAdded = "" : introwSpan = 1

            If IsNothing(dtHdr) Then Exit Sub

            If dtHdr.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='0' width='100%' border='0'>")
            Response.Write("<tr height='22'>")


            If strHelpType = "VPOPR" Then
                iColumn = 9
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>PO No</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Store</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & IIf(IsBind > 0, "Processor", "Supplier") & "</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Material</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Order Qty</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Received Qty</td>")
                If IsBind > 0 Then
                    iColumn = 11
                    Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Issue RawMaterial</td>")
                    Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Process</td>")
                End If
                Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Already Issued</td>")
                Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Issued Challan No</td>")
                Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Remaining Qty.</td>")
                Response.Write("</tr>")

                intStartRow = (intSelectedPage * intPageSize)
                For intLoop = intStartRow To DataSet.Tables(0).Rows.Count - 1

                    If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For


                    If IsBind > 0 Then
                        IsSelect = Val(dtHdr.Rows(intLoop).Item("IsUsed"))

                        If IsSelect > 0 Then Continue For

                        'strParam = "href= " & Trim(DataSet.Tables(0).Rows(intLoop).Item("MRPHdrID")) & " "
                        'strAnchorString = "javascript:selectme(" & Chr(34) & DataSet.Tables(0).Rows(intLoop).Item("CSID") & Chr(34) & "," _
                        '& Chr(34) & strParam & Chr(34) & ")"
                        'strSetAnchorString = strAnchorString
                        strSetAnchorString = ""
                        enableDisableStyle = ""
                        dr = dtHdr.Select("DTL_RowID='" & dtHdr.Rows(intLoop).Item("DTL_RowID") & "'")
                        'introwSpan = dr.Length
                        Response.Write("<tr  height='22'>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("IIVPONO")) & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("Store")) & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("Vendor")) & "&nbsp;</a>")
                        Response.Write("</td>")


                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("ItemDS")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("OrderQty")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("RQty")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        If dr.Length > 0 Then
                            Response.Write("<table cellSpacing='0' cellPadding='0' width='100%' border='0'>")

                            For T = 0 To dr.Length - 1

                                Response.Write("<tr>")
                                Response.Write("<td>" & Trim(dr(T).Item("RMaterialDS")) & "</td>")
                                Response.Write("</tr>")
                                dr(T).Item("IsUsed") = 1
                            Next
                            Response.Write("</table>")
                        End If
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("ProcessDS")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("UsedQty") - dtHdr.Rows(intLoop).Item("ReturnedQty")) & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & dtHdr.Rows(intLoop).Item("IssueChallanNo") & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("RemQty")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    Else
                        Response.Write("<tr  height='22'>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("IIVPONO")) & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("Store")) & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("Vendor")) & "&nbsp;</a>")
                        Response.Write("</td>")


                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Trim(dtHdr.Rows(intLoop).Item("ItemDS")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("OrderQty")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("RQty")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("UsedQty") - dtHdr.Rows(intLoop).Item("ReturnedQty")) & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & dtHdr.Rows(intLoop).Item("IssueChallanNo") & "&nbsp;</a>")
                        Response.Write("</td>")

                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                        Response.Write("<a class='AncHomePage' '" & strSetAnchorString & "'>" & Val(dtHdr.Rows(intLoop).Item("RemQty")) & "&nbsp;</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    End If

                Next
               

                ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14
                intRemainder = 0 : intTotalPages = 1
                If dtHdr.Rows.Count > 0 Then intTotalPages = Val(dtHdr.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, intTotalPages)
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14


            ElseIf strHelpType = "STK" Then

                If IsBind > 0 Then DtDistinct_VPO = dtHdr.DefaultView.ToTable(True, "VDTL_RowID", "RM_RowID", "PR_RowID", "RMaterialDS", "ProcessDS")

                iColumn = IIf(IsBind > 0, 6, 5)

                Response.Write("<td  width='1%' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>PO No</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Challan No</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>" & IIf(IsBind > 0, "Processor", "Supplier") & "</td>")
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Material</td>")
                If IsBind > 0 Then Response.Write("<td valign=middle align=center colspan='2' class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Raw Material & Process</td>")
                Response.Write("<td width='1%' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Received Qty</td>")
                intStartRow = (intSelectedPage * intPageSize)
                For intLoop = intStartRow To DtDistinct_PO.Rows.Count - 1
                    If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                    strAnchorString = " href=javascript:selectme(" & Chr(34) & Server.UrlEncode(DtDistinct_PO.Rows(intLoop).Item("ChallanNO")) & Chr(34) & "," & Chr(34) & Trim(DtDistinct_PO.Rows(intLoop).Item("CPO_DTL")) & Chr(34) & "," & Chr(34) & Val(DtDistinct_PO.Rows(intLoop).Item("RemQty")) & Chr(34) & ") "
                    strSetAnchorString = strAnchorString

                    Response.Write("<tr  height='22'>")
                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' " & strSetAnchorString & ">" & Trim(DtDistinct_PO.Rows(intLoop).Item("IIVPONO")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' " & strSetAnchorString & " >" & Trim(DtDistinct_PO.Rows(intLoop).Item("ChallanNO")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' " & strSetAnchorString & " >" & Trim(DtDistinct_PO.Rows(intLoop).Item("Vendor")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' " & strSetAnchorString & ">" & Trim(DtDistinct_PO.Rows(intLoop).Item("ItemDS")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    If IsBind > 0 Then


                        Response.Write("<td align=center valign=top  class='BorderRight BorderBottom' colspan='2'>")
                        dr = DtDistinct_VPO.Select("VDTL_RowID='" & Trim(DtDistinct_PO.Rows(intLoop).Item("VDTL_RowID")) & "'")
                        If dr.Length > 0 Then
                            Dim RW As String = ""
                            Response.Write("<table cellSpacing='0' cellPadding='0' width='100%' border='0'>")
                            Response.Write("<tr height='22'><td class='silver bold XXSmall BorderRightWhite BorderBottomWhite' align='center'>Raw Material</td><td align='center' class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Process</td></tr>")
                            For T = 0 To dr.Length - 1

                                If Trim(dr(T).Item("RM_RowID")) = RW Then Continue For
                                dr1 = DtDistinct_VPO.Select("VDTL_RowID='" & Trim(dr(T).Item("VDTL_RowID")) & "' And RM_RowID='" & Trim(dr(T).Item("RM_RowID")) & "'")
                                Response.Write("<tr>")
                                Response.Write("<td class='BorderRight'>" & Trim(dr(T).Item("RMaterialDS")) & "</td>")
                                Response.Write("<td>")
                                For P = 0 To dr1.Length - 1
                                    If P > 0 Then Response.Write("<br>")
                                    Response.Write(Trim(dr1(P).Item("ProcessDS")))
                                Next
                                Response.Write("</td>")
                                Response.Write("</tr>")
                                RW = Trim(dr(T).Item("RM_RowID"))
                            Next
                            Response.Write("</table>")
                        End If

                        Response.Write("</td>")

                    End If

                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' " & strSetAnchorString & " >" & Val(DtDistinct_PO.Rows(intLoop).Item("RemQty")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next
                ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14

                intRemainder = 0 : intTotalPages = 1
                If DtDistinct_PO.Rows.Count > 0 Then intTotalPages = Val(DtDistinct_PO.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, intTotalPages)
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14

                Exit Sub
            End If

            Response.Write("<tr><td colspan='" & iColumn & "'  class='silver BorderPageBottom'>&nbsp;</td></tr>")
            Response.Write("</table>")



        End Sub

#End Region

#Region " Server Click "
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cboPActivity.SelectedIndexChanged, BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/BuyerEaseBH.MadeupHelpMRPRef,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("MRPRefHelp", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/MRPRefHelp.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('MadeupHelpMRPRef', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
