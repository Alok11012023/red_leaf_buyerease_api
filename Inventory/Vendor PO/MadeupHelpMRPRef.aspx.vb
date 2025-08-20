Namespace BuyerEaseBH


    Partial Class MadeupHelpMRPRef
        Inherits System.Web.UI.Page

        Protected WithEvents cboSearchFld As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public dr() As DataRow
        Public dt_31_36, dtHdr_01, dtDtl_01, dt_11 As DataTable
        Public strMRPRefDesc, strActivityID, strActivityIDfilter, strItemIDfilter As String

        Public HelpButtonOnSelction, SerachArray(), VendorID, VPO_RowID As String


        Public strFilterString, strFilterArray(), strVendorID_F, strActivity_F, strItem_F, strMaterial_F, strMRP_F, strHelpType As String
        Public intPageSize, intSelectedPage, intTotalPages, intdtFormat, intType, FieldIndex As Integer
        Public strProductID, strItemDescr, strItemID, strFilterVal, strFrmState, strCallingRef As String
        Public strRemoveStatus, strOptionID, HelpIdField, HelpTextfield, strParam, strItemType, sValueTest As String
        Public intLoadAll, intproductsel, ShowHeaderHelpType As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(MadeupHelpMRPRef))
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
            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            HelpButtonOnSelction = Trim(Request("ButtonOnSelction"))

            'Return Parameters


            'Selection Filter
            strHelpType = Trim(Request("HelpType"))
            strFilterString = Trim(Request("Search"))
            ShowHeaderHelpType = 0
            If strHelpType = "MRP_VPO01_1" Then
                ShowHeaderHelpType = 1
            End If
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
            strMRPRefDesc = "Add MRP Ref in " & IIf(strHelpType = "MRP_VPO01", "Supplier Purchase Order", IIf(strHelpType = "MRP_VPO31", "Job Work Order", IIf(strHelpType = "MRP_VPO01_1", "Supplier PO Material", IIf(strHelpType = "MRP_VPO36", "Internal Work Order", "Processer Order"))))

           

            If Not Page.IsPostBack Then
                FillComboBox()
            End If



            If Not FillDetail() Then
            End If

            

            Me.Title = strMRPRefDesc
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()

        End Sub
#Region " Load Data "

        Private Sub FillFilterData()
            strFilterArray = strFilterString.Split("|")
            If strHelpType = "MRP_VPO01" Then
                If strFilterArray.Length > 0 Then
                    strVendorID_F = strFilterArray(0) '0 Index For VendorID
                End If
            ElseIf strHelpType = "MRP_VPO11" Then
                If strFilterArray.Length > 0 Then
                    strVendorID_F = strFilterArray(0) '0 Index For VendorID
                End If
            Else
                If strFilterArray.Length < 3 Then Exit Sub
                strVendorID_F = strFilterArray(0) '0 Index For VendorID
                strActivity_F = strFilterArray(1) '1 Index For Production Activity
                strItem_F = strFilterArray(2)     '2 Index For Item ID

            End If
        End Sub

        Private Sub FillComboBox()
            Dim strSql As String
            Dim intloop As Integer
            strSql = " SELECT Gen.pGenRowID As MainID, Gen.MainDescr " & _
                        " FROM GenMSt Gen  " & _
                        " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' " & _
                        "       And ur.OptionID = '" & strOptionID & "' " & _
                        "       And ur.ExtraParam = Gen.pGenRowID "
            strSql += " Where GenID = '045'  And Gen.numVal3 = 3  "
            If strActivity_F <> "" Then
                strSql += " And Gen.pGenRowID='" & strActivity_F & "' "
            End If
            strSql += "  Order by Gen.pGenRowID "
            DataSet = CommonFxn.GetData(strSql)
            cboPActivity.Items.Clear()

            If strActivityIDfilter = "" Then
                FrontObject.Add2DropDown(cboPActivity, "[ALL]", "ALL")
            End If

            For intloop = 0 To DataSet.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboPActivity, DataSet.Tables(0).Rows(intloop).Item("MainDescr"), DataSet.Tables(0).Rows(intloop).Item("MainID"))
            Next
            'Select Activity Type
            If Trim(strActivityID) <> "" Then FrontObject.FindDropDown(cboPActivity, Trim(strActivityID))
        End Sub

        Private Function FillDetail(Optional ByVal strProcRange As String = "") As Boolean
            Dim strQry, strSql, strSearch, arrVal(), strActivitySelect As String

            strActivitySelect = cboPActivity.SelectedItem.Value
            arrVal = (strFrmState.Split("~"))(0).Split("|")
            If arrVal.Length < 25 Then ReDim Preserve arrVal(24)
            If Not IsPostBack Then txtSearch.Value = arrVal(5)

            strSearch = Trim(txtSearch.Value)
            strFilterVal = "All Item(s)"
            strQry = "" : strSql = ""

            If strHelpType = "MRP_VPO31" Or strHelpType = "MRP_VPO36" Then 'Only Used in VPOTypeID 01------------------------By Deepak 31Oct2014
                SerachArray = Split(strFilterString, "|")
                If SerachArray.Length > 1 Then
                    VendorID = SerachArray(0)
                End If
                'strQry = "Select ROW_NUMBER() OVER(Order By MRPHDR.pRowID) AS RowNumber,Hdr.pRowID As Hdr_ID,Isnull(Hdr.IIPoNO,'')  as Hdr_IIPoNO,Isnull(Hdr.BuyerPONo,'')  as Hdr_BuyerPONo,CS.pRowID As CSID,CS.ComponentID As ActivityID,Isnull(Activity.MainDescr,'') As Activity,Isnull(CS.AddOnInfo,'') As AddOnInfo,CS.RecEnable, "  'POMRPCostSheet Table Feild
                'strQry &= " MRPHDR.pRowID As MRPHdrID, "  'POMRPHdr Table Feild
                'strQry &= "PODtl.pRowID As POItemDtlID,PODtl.ItemID,PODtl.OrderQty,PODtl.QCQty,PODtl.ProdQTy,Isnull(PODHdr.ItemSet,'') AS PO_ItemSetCode,Isnull(Style.ItemDescr,'') AS ItemDescr,Isnull(Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),''),'') As IntroCode " 'POItemDtl And POItemHdr

                ''Color And Size Group
                'strQry &= " ,Isnull(Color.MainDescr,'') As ColorName,Isnull(PODtl.ColorID,'') As ColorID,Isnull(Size.MainDescr,'') As SizeGroup,Isnull(PODHdr.SizeGroupID,'') As SizeGroupID,Count(PInp.pRowID) As PINP,Count(POut.pRowID) As POUT "
                ''Color And Size Group
                'strQry &= " from POMRPCOSTSHEET CS "
                'strQry &= " Inner Join POMRPHdr MRPHDR on CS.POMRPHdrID=MRPHDR.pRowID " 'MRPHDR To MRPCostSheet
                'strQry &= " Inner Join POItemDtl PODtl on PODtl.pRowID=MRPHDR.POItemDtlID " 'POMRPHdr To POItemDtl

                'strQry &= " Inner Join POItemHdr PODHdr on PODHdr.pRowID=PODtl.POItemHdrID " 'POItemDtl To POItemHdr
                'strQry &= " Left Join ItemMst Style on Style.pRowID=PODtl.ItemID " 'POItemDtl To ItemMst
                'strQry &= " Inner Join POHdr Hdr on Hdr.pRowID=PODHdr.POID  "
                'strQry &= " Left Join GenMst Color On Color.pGenRowID=PODtl.ColorID And Color.GenID='010'  " 'POItemDtl To For Color

                'strQry &= " Left Join GenMst Size On Size.pGenRowID=PODHdr.SizeGroupID And Size.GenID='025'  " 'POItemDtl To For Size Group

                'strQry &= " Left Join GenMst Activity on Activity.pGenRowID=CS.ComponentID And Activity.GenID = '045' And Activity.numVal3 = 3 " 'MRPCostSheet To GenMst From Activity
                'strQry &= " Left Join POMRPInputMaterial PInp On PInp.POMRPCOSTSHEETID=CS.pRowID Left Join POMRPInputMaterial POut On POut.POMRPCOSTSHEETID=CS.pRowID "
                'strQry &= " Where CS.ComponentType=2 "

                ''Hide For Test
                'strQry &= " And MRPHDR.Status='70' "
                '' And Isnull(CS.VendorID,'')='" & VendorID & "'
                'strQry &= "And CS.pRowID Not In "
                'strQry &= "(Select MRPCostSheetID from VPOMRPRef Ref "
                'strQry &= "Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID "
                'strQry &= "Where Hdr.VPOTypeID in ('31','36') "
                'strQry &= ")"


                'If strActivity_F <> "" And strItem_F <> "" Then
                '    strQry &= " And CS.ComponentID='" & strActivity_F & "' And PODtl.ItemID='" & strItem_F & "' "
                'Else
                '    If cboPActivity.SelectedIndex > 0 And strActivitySelect <> "" Then
                '        strQry &= " And CS.ComponentID='" & strActivitySelect & "' "
                '    End If
                'End If



                ''-- Quick Search ----------------------------------------
                'If Trim(txtSearch.Value <> "") Then
                '    strQry &= " And "
                '    strSearch = Trim(txtSearch.Value)
                '    strQry &= " ((Isnull(Hdr.IIPoNO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                '         " Or Hdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strSearch), 3), "'", "''") & "%' " & _
                '        " Or MRPHDR.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strSearch), 3), "'", "''") & "%' " & _
                '        " Or Isnull(Activity.MainDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                '        " ))"
                'End If
                ''-- Quick Search ----------------------------------------

                ''-- Group By---------------------------------------------
                'strQry &= " Group By  MRPHDR.pRowID,Hdr.pRowID,Isnull(Hdr.IIPoNO,''),Isnull(Hdr.BuyerPONo,''), "
                'strQry &= " CS.pRowID,CS.ComponentID,Isnull(Activity.MainDescr,''),Isnull(CS.AddOnInfo,''), "
                'strQry &= " CS.RecEnable,  MRPHDR.pRowID, PODtl.pRowID,PODtl.ItemID,PODtl.OrderQty,PODtl.QCQty,PODtl.ProdQTy, "
                'strQry &= " Isnull(PODHdr.ItemSet,''),Isnull(Style.ItemDescr,''), "
                'strQry &= " Isnull(Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),''),''), "
                'strQry &= " Isnull(Color.MainDescr,''),Isnull(PODtl.ColorID,''),Isnull(Size.MainDescr,''),Isnull(PODHdr.SizeGroupID,'') "
                'strQry &= " Having Count(PInp.pRowID)>0 OR Count(POut.pRowID)>0 "
                ''-- Group By---------------------------------------------

                'New Customization Multiple Job Worker Order By DK-11AUG15
                strQry = "Select ROW_NUMBER() OVER(Order By MRPHdrID) AS RowNumber,*  "
                strQry &= " From ( " & _
                    "Select Hdr.pRowID As Hdr_ID,Isnull(Hdr.IIPoNO,'')  as Hdr_IIPoNO,Isnull(Hdr.BuyerPONo,'')  as Hdr_BuyerPONo, " & _
                    "CS.pRowID As CSID,CS.ComponentID As ActivityID,Isnull(Activity.MainDescr,'') As Activity,Isnull(CS.AddOnInfo,'') As AddOnInfo,CS.RecEnable, " & _
                    "MRPHDR.pRowID As MRPHdrID,PODtl.pRowID As POItemDtlID,PODtl.ItemID,PODtl.OrderQty,PODtl.QCQty,PODtl.ProdQTy,Isnull(PODHdr.CustomerItemRef,'') AS PO_ItemSetCode, " & _
                    "Isnull(Style.ItemDescr,'') AS ItemDescr,Isnull(Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),''),'') As IntroCode, " & _
                    "Isnull(Color.MainDescr,'') As ColorName,Isnull(PODtl.ColorID,'') As ColorID,Isnull(Size.MainDescr,'') As SizeGroup,Isnull(PODHdr.SizeGroupID,'') As SizeGroupID, " & _
                    "Isnull(Sum(INP.TStatus),0) As TStatus_I,Isnull(Count(INP.MRP_MATROWID),0) As TCount_I, " & _
                    "Isnull(Sum(OUT.TStatus),0) As TStatus_O,Isnull(Count(OUT.MRP_MATROWID),0) As TCount_O  "

                strQry &= "from POMRPCOSTSHEET CS "

                strQry &= "Inner Join POMRPHdr MRPHDR on CS.POMRPHdrID=MRPHDR.pRowID " & _
                    "Inner Join POItemDtl PODtl on PODtl.pRowID=MRPHDR.POItemDtlID " & _
                    "Inner Join POItemHdr PODHdr on PODHdr.pRowID=PODtl.POItemHdrID And PODHdr.Qty > PODHdr.ShippedQty " & _
                    "Inner Join POHdr Hdr on Hdr.pRowID=PODHdr.POID " & _
                    "Left Join ItemMst Style on Style.pRowID=PODtl.ItemID " & _
                    "Left Join GenMst Color On Color.pGenRowID=PODtl.ColorID And Color.GenID='010' " & _
                    "Left Join GenMst Size On Size.pGenRowID=PODHdr.SizeGroupID And Size.GenID='025' " & _
                    "Left Join GenMst Activity on Activity.pGenRowID=CS.ComponentID And Activity.GenID = '045' And Activity.numVal3 = 3 " & _
                    "Left Join MRP_INPMATERIAL INP on INP.CSID= CS.pRowID " & _
                    "Left Join MRP_OUTMATERIAL OUT on OUT.CSID= CS.pRowID "

                strQry &= "Where CS.ComponentType=2 And MRPHDR.Status='70' "

                If strActivity_F <> "" Then
                    strQry &= " And CS.ComponentID='" & strActivity_F & "' /*And PODtl.ItemID='" & strItem_F & "'*/ "
                Else
                    If cboPActivity.SelectedIndex > 0 And strActivitySelect <> "" Then
                        strQry &= " And CS.ComponentID='" & strActivitySelect & "' "
                    End If
                End If


                '-- Quick Search ----------------------------------------
                If Trim(txtSearch.Value <> "") Then
                    strQry &= " And "
                    strSearch = Trim(txtSearch.Value)
                    strQry &= " ((Isnull(Hdr.IIPoNO,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                         " Or Hdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strSearch), 3), "'", "''") & "%' " & _
                        " Or MRPHDR.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strSearch), 3), "'", "''") & "%' " & _
                        " Or Isnull(Activity.MainDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " ))"
                End If
                '-- Quick Search ----------------------------------------


                strQry &= "Group BY CS.pRowID,Isnull(PODHdr.CustomerItemRef,''), MRPHDR.pRowID,Hdr.pRowID,Isnull(Hdr.IIPoNO,''),Isnull(Hdr.BuyerPONo,''), " & _
                    "CS.ComponentID,Isnull(Activity.MainDescr,''),Isnull(CS.AddOnInfo,''),CS.RecEnable, " & _
                    "MRPHDR.pRowID,PODtl.pRowID,PODtl.ItemID,PODtl.OrderQty,PODtl.QCQty,PODtl.ProdQTy,Isnull(PODHdr.ItemSet,''),Isnull(Style.ItemDescr,''),Style.ItemNo, " & _
                    "Isnull(Color.MainDescr,''),Isnull(PODtl.ColorID,''),Isnull(Size.MainDescr,''),Isnull(PODHdr.SizeGroupID,'') "



                strQry &= " ) As T "

                strQry &= "Where (TCount_I>0 And TCount_O>0) And ((TStatus_I<TCount_I) AND (TStatus_O<TCount_O)) "
                'New Customization Multiple Job Worker Order By DK-11AUG15


                DataSet = CommonFxn.GetData(strQry)

                If IsNothing(DataSet) Then Return False

                dt_31_36 = DataSet.Tables(0)


                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14
                Dim intRemainder As Integer
                intRemainder = 0 : intTotalPages = 1
                If dt_31_36.Rows.Count > 0 Then intTotalPages = Val(dt_31_36.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14


            ElseIf strHelpType = "MRP_VPO01" Then 'Only Used in VPOTypeID 01-----------------------------------------------By Deepak 21Nov2014
                SerachArray = Split(strFilterString, "|")
                If SerachArray.Length > 1 Then
                    VendorID = SerachArray(0)
                End If
                strQry &= "Select  ROW_NUMBER() OVER(Order By PO_ID,POItem_ID,MRP_HdrID,MRP_CSID) AS RowNumber,Isnull(CS_ConsumQty,0)-Isnull(ARefQty,0) As CS_RConsumQty,* From "
                strQry &= " (Select 0 As Mat_Type, "
                strQry &= " ISNULL(PO.pRowID,'') As PO_ID,Isnull(PO.IIPoNO,'')  as PO_IIPoNO,Isnull(PO.BuyerPONo,'')  as PO_BuyerPONo,Isnull(ItemHdr.CustomerItemRef,'') POItem_SetCode,ItemDtl.pRowID As POItem_ID,Isnull(Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),''),'') As Item_IntroCode, "
                strQry &= " MRP.pRowID As MRP_HdrID,MRP_CS.pRowID As MRP_CSID,'' As MRP_RMat_RowID, "
                strQry &= " Isnull(MRP_CS.Rate,0) As CS_Rate,Isnull(MRP_CS.TotalConsumptionQty,0) As CS_ConsumQty, "
                strQry &= " Isnull(MRP_CS.MaterialID,'') As CS_MaterialID,Isnull(MtrMst.ItemNo,'') As Mat_MatNo,Isnull(MtrMst.ItemDescr,'') As Mat_MatDescr, "
                strQry &= " Isnull(CGMst.MainDescr,'') As Mat_CUnit,Isnull(MRP_CS.CUnitID,'') As Mat_CUnitID, Isnull(PGMst.MainDescr,'') As Mat_PUnit,Isnull(MtrMst.PurchUnitID2,'') As Mat_PUnitID, "
                strQry &= " Isnull(MtrMst.Numval1,0) As IsColor,Isnull(MtrMst.Numval2,0) As IsSize,Isnull(MtrMst.Numval4,0) As IsDate, "
                strQry &= " Isnull(MRP_CS.ColorID,'') As CS_ColorID,Isnull(Color.MainDescr,'') As CS_ColorDs,Isnull(MRP_CS.MaterialWidth,'') As CS_MatWidth,MRP.PoItemDtlID, "

                strQry &= "(Select Sum(Isnull(VRef.ActualRefQty,0)) from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID " & _
                    " Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID " & _
                    " Where VHDR.VPOTypeID='01' And VRef.MRPCostsheetID=MRP_CS.pRowID And VRef.recEnable=1 And VDTL.recEnable=1) As ARefQty "

                strQry &= " from POMRPCostSheet MRP_CS "
                strQry &= " Inner Join POMRPHdr MRP on MRP.pRowID=MRP_CS.POMRPHdrID "
                strQry &= " Inner Join POItemDTl ItemDtl on ItemDtl.pRowID=MRP.POItemDtlID "
                strQry &= " Inner Join POItemHdr ItemHdr on ItemHdr.pRowID=ItemDtl.POItemHdrID And ItemHdr.Qty > ItemHdr.ShippedQty"
                strQry &= " Inner Join POHdr PO on PO.pRowID=ItemHdr.POID  "
                strQry &= " Left Join ItemMst Item on Item.pRowID=ItemDtl.ItemID "
                strQry &= " Left Join VwMaterialMst MtrMst on MtrMst.pRowID=MRP_CS.MaterialID  "
                strQry &= " Left Join GenMst PGMst On PGMst.pGenRowID=MtrMst.PurchUnitID2 And PGMst.GenID='050'  "
                strQry &= " Left Join GenMst CGMst On CGMst.pGenRowID=Isnull(MRP_CS.CUnitID,'') And CGMst.GenID='050' "
                strQry &= " Left Join GenMst Color On Color.pGenRowID=MRP_CS.ColorID And Color.GenID='010' "
                strQry &= " Where  MRP_CS.recEnable=1 And MRP_CS.ComponentType=1 And MRP_CS.Buy=0 And MRP.Status in ('70')  "

                'strQry &= " And  Isnull(MRP_CS.pRowID,'') Not In "
                'strQry &= "("
                'strQry &= " Select Isnull(MRPCostSheetID,'') from VPOMRPRef Ref Where Isnull(MRPRefType,0)=0 And RecEnable=1 And  "
                'strQry &= " Isnull(VPOItemDtlID,'') In (Select pRowID from VPOItemDtl Where VPOHdrID In (Select pRowID from VPOHDr Where VPOTypeID='01')) "
                'strQry &= ")"

                strQry &= " Union All  "
                strQry &= " Select 1 As Mat_Type, "
                strQry &= " ISNULL(PO.pRowID,'') As PO_ID,Isnull(PO.IIPoNO,'')  as PO_IIPoNO,Isnull(PO.BuyerPONo,'')  as PO_BuyerPONo,Isnull(ItemHdr.CustomerItemRef,'') POItem_SetCode,ItemDtl.pRowID As POItem_ID,Isnull(Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),''),'') As Item_IntroCode, "
                strQry &= " MRP.pRowID As MRP_HdrID,CS.pRowID As MRP_CSID,RW.pRowID As MRP_RMat_RowID, "
                strQry &= " Isnull(RW.Rate,0) As CS_Rate,Isnull(RW.ReqTotalQty,0) As CS_ConsumQty, "
                strQry &= " Isnull(RW.RMaterialID,'') As CS_MaterialID,Isnull(RMat.ItemNo,'') As Mat_MatNo,Isnull(RMat.ItemDescr,'') As Mat_MatDescr, "
                strQry &= " Isnull(CGMst.MainDescr,'') As Mat_CUnit,Isnull(RW.CUnitID,'') As Mat_CUnitID, Isnull(PGMst.MainDescr,'') As Mat_PUnit,Isnull(RMat.PurchUnitID2,'') As Mat_PUnitID, "
                strQry &= " Isnull(RMat.Numval1,0) As IsColor,Isnull(RMat.Numval2,0) As IsSize,Isnull(RMat.Numval4,0) As IsDate, "
                strQry &= " Isnull(RW.ColorID,'') As CS_ColorID,Isnull(Color.MainDescr,'') As ColorDs,Isnull(RW.Width,'') As CS_MatWidth,MRP.PoItemDtlID, "

                strQry &= "(Select Sum(Isnull(VRef.ActualRefQty,0)) from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID " & _
                   " Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID " & _
                   " Where VHDR.VPOTypeID='01' And VRef.MRPCostsheetID=CS.pRowID And VRef.MRPRawMaterialID= RW.pRowID  And VRef.recEnable=1 And VDTL.recEnable=1) As ARefQty "

                strQry &= " from POMRPRawMaterial RW "
                strQry &= " Inner Join POMRPCostSheet CS on CS.pRowID=RW.POMRPCSID "
                strQry &= " Inner Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID "
                strQry &= " Inner Join POItemDTl ItemDtl on ItemDtl.pRowID=MRP.POItemDtlID "
                strQry &= " Inner Join POItemHdr ItemHdr on ItemHdr.pRowID=ItemDtl.POItemHdrID And ItemHdr.Qty > ItemHdr.ShippedQty "
                strQry &= " Inner Join POHdr PO on PO.pRowID=ItemHdr.POID  "
                strQry &= " Left Join ItemMst Item on Item.pRowID=ItemDtl.ItemID "
                strQry &= " Left Join VwMaterialMst RMat on RMat.pRowID=RW.RMaterialID "
                strQry &= " Left Join GenMst PGMst On PGMst.pGenRowID=RMat.PurchUnitID2 And PGMst.GenID='050' "
                strQry &= " Left Join GenMst CGMst On CGMst.pGenRowID=Isnull(RW.CUnitID,'') And CGMst.GenID='050'"
                strQry &= " Left Join GenMst Color On Color.pGenRowID=RW.ColorID And Color.GenID='010'  "
                strQry &= " Where CS.Buy=1 And CS.recEnable=1  And RW.recEnable=1  And MRP.Status in ('70')  "
                'strQry &= " And  Isnull(RW.pRowID,'') Not In "
                'strQry &= "("
                'strQry &= " Select Isnull(MRPRawMaterialID,'') from VPOMRPRef Ref Where Isnull(MRPRefType,0)=1 And RecEnable=1 And  "
                'strQry &= " Isnull(VPOItemDtlID,'') In (Select pRowID from VPOItemDtl Where VPOHdrID In (Select pRowID from VPOHDr Where VPOTypeID='01')) "
                'strQry &= ")"
                strQry &= " ) As TBL Where  1=1 And (Isnull(CS_ConsumQty,0)-Isnull(ARefQty,0)>0) "



                ' -- Quick Search ----------------------------------------
                If Trim(txtSearch.Value <> "") Then
                    strQry &= " And "
                    strSearch = Trim(txtSearch.Value)
                    strQry &= " ((Isnull(Mat_MatDescr,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " Or PO_IIPoNO like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " Or MRP_HdrID like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " Or Isnull(Item_IntroCode,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " Or Isnull(Mat_MatNo,'') like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " ))"
                End If
                ' -- Quick Search ----------------------------------------


                DataSet = CommonFxn.GetData(strQry)
                If IsNothing(DataSet) Then Return False
                dtDtl_01 = DataSet.Tables(0)
                Dim DtDistinct_PO As DataTable = dtDtl_01.DefaultView.ToTable(True, "PO_ID", "MRP_HdrID")
                dtHdr_01 = DtDistinct_PO


                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14
                Dim intRemainder As Integer
                intRemainder = 0 : intTotalPages = 1
                If DtDistinct_PO.Rows.Count > 0 Then intTotalPages = Val(DtDistinct_PO.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14


            ElseIf strHelpType = "MRP_VPO11" Then 'Only Used in VPOTypeID 11-----------------------------------------------By Deepak 22Nov2014
                SerachArray = Split(strFilterString, "|")
                If SerachArray.Length > 1 Then
                    'VendorID = SerachArray(0)
                    'VPO_RowID = SerachArray(1)
                End If
                strQry = "Select t.Mat_Qty1 - ISNULL(t.ARefQty,0) As Mat_Qty,* From ("
                strQry &= "Select "
                strQry &= "ISNULL(PO.pRowID,'') As PO_RowID, Isnull(PO.IIPoNO,'') as PO_IIPoNO, Isnull(PO.BuyerPONo,'') as PO_BuyerPONo, Isnull(ItemHdr.CustomerItemRef,'') as PO_ItemSetCode,Isnull(Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),''),'') As Item_IntroCode,"
                strQry &= "MRP.pRowID As MRP_RowID,"
                strQry &= "MRPCS.pRowID As CS_RowID,MRPCS.MaterialID As CS_MatID,Isnull(Mat.ItemDescr,'') As Mat_Name,Isnull(MRPCS.ColorID,'') As Mat_ColorID,Isnull(MatColor.MainDescr,'') As Mat_ColorDS,Isnull(MRPCS.MaterialWidth,'') As Mat_Width, Isnull(TotalConsumptionQty,0) As Mat_Qty1,"
                strQry &= "MRPRM.pRowID As RM_RowID,MRPRM.RMaterialID As RM_ID,Isnull(RMat.ItemDescr,'') As RMat_Name,Isnull(MRPRM.ColorID,'') As RMat_ColorID,Isnull(RMatColor.MainDescr,'') As RMat_ColorDS,Isnull(MRPRM.Width,'') As RMat_Width,Isnull(MRPRM.ReqTotalQty,0) As RMat_ReqTotalQty,"
                strQry &= "MRPPR.ProcessID As PR_ProcessID,ISNULL(Process.MainDescr,'') As PR_ProcessName,Isnull(MRPPR.AddOnInfo,'') As PR_AddOn,Isnull(MRPPR.Rate,0) As PR_Rate,Isnull(MRPPR.WastePage,0) As PR_Waste, "

                strQry &= "(Select Sum(Isnull(VRef.ActualRefQty,Isnull(VRef.materialQty,0))) from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID " & _
                   " Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID " & _
                   " Where VHDR.VPOTypeID='11' And VRef.MRPCostsheetID=MRPCS.pRowID And VRef.recEnable=1 And VDTL.recEnable=1) As ARefQty "

                strQry &= " from POMRPProcActivity MRPPR "
                strQry &= " Left Join GenMst Process On Process.pGenRowID = MRPPR.ProcessID And Process.GenID = '045' And Process.numVal3 = 8 "
                strQry &= " Inner Join POMRPRawMaterial MRPRM on MRPRM.pRowID=MRPPR.POMRPRMID "
                strQry &= " Left Join vwMaterialMst RMat on  RMat.pRowID=MRPPR.RMaterialID "
                strQry &= " Left Join GenMst RMatColor On RMatColor.pGenRowID=MRPRM.ColorID And RMatColor.GenID='010' "
                strQry &= " Inner Join POMRPCostSheet MRPCS on MRPCS.pRowID=MRPRM.POMRPCSID And MRPCS.Buy=1 "
                strQry &= " Left Join vwMaterialMst Mat on  Mat.pRowID=MRPCS.MaterialID   "
                strQry &= " Left Join GenMst MatColor On MatColor.pGenRowID=MRPCS.ColorID And MatColor.GenID='010' "
                strQry &= " Inner Join POMRPHdr MRP on MRP.pRowID=MRPCS.POMRPHdrID "
                strQry &= " Inner Join POItemDTl ItemDtl on ItemDtl.pRowID=MRP.POItemDtlID  "
                strQry &= " Inner Join POItemHdr ItemHdr on ItemHdr.pRowID=ItemDtl.POItemHdrID And ItemHdr.Qty > ItemHdr.ShippedQty "
                strQry &= " Inner Join POHdr PO on PO.pRowID=ItemHdr.POID"
                strQry &= " Left Join ItemMst Item on Item.pRowID=ItemDtl.ItemID "
                strQry &= " Where 1=1 And MRP.Status in ('70') "
                'strQry &= " And MRPCS.pRowID Not In "
                'strQry &= " (Select MRPCostSheetID from VPOMRPRef Where RecEnable=1 And Isnull(VPOItemDtlID,'') In (Select pRowID from VPOItemDtl Where VPOHDRID in (Select pRowID from VPOHdr Where VPOTypeID='11'))   ) "
                strQry &= ") t Where (t.Mat_Qty1 - ISNULL(t.ARefQty,0)) > 0"

                DataSet = CommonFxn.GetData(strQry)
                If IsNothing(DataSet) Then Return False
                dt_11 = DataSet.Tables(0)
                Dim DtDistinct_PO As DataTable = dt_11.DefaultView.ToTable(True, "PO_RowID", "MRP_RowID")


                ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
                Dim intRemainder As Integer
                intRemainder = 0 : intTotalPages = 1
                If DtDistinct_PO.Rows.Count > 0 Then intTotalPages = Val(DtDistinct_PO.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14

            ElseIf strHelpType = "MRP_VPO01_1" Then
                strQry = "  Select ReturnValues+'|'+Cast(Isnull(TotalConsumptionQTy,0)-Isnull(ARefQty,0) As varchar(Max)) AS ReturnValues, "
                strQry &= "BuyerPoNo,ItemNo,MRP,MaterialName,TotalConsumptionQTy,Rate,MaterialID,ColorID,ARefQty,Isnull(TotalConsumptionQTy,0)-Isnull(ARefQty,0) As TConsumQty  "
                strQry &= "From ( "
                strQry &= "Select '0|'+CS.pRowID+'| |'+Convert(varchar,Isnull(CS.TotalConsumptionQTy,0))+'|'+Convert(varchar,Isnull(CS.Rate,0))+'|'+MRP.pRowID +'|'+Isnull(MRP.POitemDtlID,'')  As ReturnValues, "
                strQry &= "POHdr.BuyerPONo,Replace(ItemMst.ItemNo,'0','')ItemNo, MRP.pRowID As MRP,Isnull(Mst.ItemDescr,'') As MaterialName, Isnull(CS.TotalConsumptionQTy,0) As TotalConsumptionQTy, "
                strQry &= "Isnull(CS.Rate,0) As Rate,CS.MaterialID,Isnull(CS.ColorID,'') As ColorID,Isnull((Select Sum(Isnull(VRef.ActualRefQty,0)) "
                strQry &= "from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID "
                strQry &= "Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID Where VHDR.VPOTypeID='01' And VRef.MRPCostsheetID=CS.pRowID ),0) As ARefQty "
                strQry &= "from POMRPCostSheet CS   Left Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID  Left Join VwMaterialmst Mst on Mst.pRowID=CS.MaterialID "
                strQry &= "inner join POItemDtl on MRP.POItemDtlID=POItemDtl.pRowID inner join POItemHdr on POItemDtl.POitemHdrID=POItemHdr.pRowID "
                strQry &= "inner join POHdr on POHdr.pRowID=POItemHdr.POID inner join ItemMst on ItemMst.pRowID=POItemDtl.ItemID "
                strQry &= "Where  CS.recEnable=1 And CS.ComponentType=1 And MRP.Status in ('70') And CS.Buy=0 "
                strQry &= "Union All "
                strQry &= "Select   '1|'+CS.pRowID+'|'+RW.pRowID+'|'+Convert(varchar,Isnull(RW.ReqTotalQty,0))+'|'+Convert(varchar,Isnull(RW.Rate,0))+'|'+MRP.pRowID +'|'+Isnull(MRP.POitemDtlID,'')    As ReturnValue,  "
                strQry &= "POHdr.BuyerPONo,Replace(ItemMst.ItemNo,'0','')ItemNo, MRP.pRowID As MRP,Isnull(RMst.ItemDescr,'') As MaterialName,Isnull(RW.ReqTotalQty,0) As TotalConsumptionQTy, "
                strQry &= "Isnull(RW.Rate,0) As Rate,RW.RMaterialID,Isnull(RW.ColorID,'') As ColorID,Isnull((Select Sum(Isnull(VRef.ActualRefQty,0))  "
                strQry &= "from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID  "
                strQry &= "Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID Where VHDR.VPOTypeID='01' And VRef.MRPCostsheetID=CS.pRowID  "
                strQry &= "And VRef.MRPRawMaterialID= RW.pRowID),0) As ARefQty "
                strQry &= "from POMRPRawMaterial RW  Left Join VwMaterialmst RMst on RMst.pRowID=RW.RMaterialID   "
                strQry &= "Inner Join POMRPCostSheet CS on CS.pRowID=RW.POMRPCSID  Inner Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID  "
                strQry &= "inner join POItemDtl on MRP.POItemDtlID=POItemDtl.pRowID inner join POItemHdr on POItemDtl.POitemHdrID=POItemHdr.pRowID And POItemHdr.Qty > POItemHdr.ShippedQty "
                strQry &= "inner join POHdr on POHdr.pRowID=POItemHdr.POID inner join ItemMst on ItemMst.pRowID=POItemDtl.ItemID "
                strQry &= "Where CS.recEnable=1 And CS.ComponentType=1 And RW.recEnable=1 And CS.Buy=1 "
                strQry &= " ) As Temp Where 1=1      "
                strQry &= "And   Isnull(TotalConsumptionQTy,0)-Isnull(ARefQty,0)>0 "

                If strFilterString <> "" Then
                    strQry &= " And " & strFilterString
                End If

                '-- Quick Search ----------------------------------------
                If Trim(txtSearch.Value <> "") Then
                    strQry &= " And "
                    strSearch = Trim(txtSearch.Value)
                    strQry &= " ((BuyerPoNo like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                         " Or ItemNo like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " Or MRP like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " Or MaterialName like '%" & Replace(Trim(strSearch), "'", "''") & "%' " & _
                        " ))"
                End If
                '-- Quick Search ----------------------------------------

                DataSet = CommonFxn.GetData(strQry)
                If IsNothing(DataSet) Then Return False

                dtHdr_01 = DataSet.Tables(0)


                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14
                Dim intRemainder As Integer
                intRemainder = 0 : intTotalPages = 1
                If dtHdr_01.Rows.Count > 0 Then intTotalPages = Val(dtHdr_01.Rows.Count)
                intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
                If intRemainder > 0 Then intTotalPages += 1
                intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
                ' --- Compute Total Number of Pages Start----------------------By Deepak 21 Nov,14

            End If



            Return True
        End Function

        Public Sub FillGrid_31_36()
            Dim intLoop, introwSpan, intStartRow As Integer
            Dim enableDisableStyle, strAnchorString, strSetAnchorString, strLastAdded As String

            strLastAdded = "" : introwSpan = 1

            If IsNothing(dt_31_36) Then Exit Sub

            If dt_31_36.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>PO Tem No</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Buyer PO No</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>MRP Ref</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Production <br> Activity</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Description</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Set Code</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item Descr</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Color</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Size Group</td>")

            Response.Write("</tr>")

            intStartRow = (intSelectedPage * intPageSize)

            For intLoop = intStartRow To DataSet.Tables(0).Rows.Count - 1

                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                Dim List As ListItem
                List = cboPActivity.Items.FindByValue(Trim(DataSet.Tables(0).Rows(intLoop).Item("ActivityID")))
                If Not List Is Nothing Then

                    strParam = " " & Trim(DataSet.Tables(0).Rows(intLoop).Item("MRPHdrID")) & " "
                    strAnchorString = "javascript:selectme(" & Chr(34) & DataSet.Tables(0).Rows(intLoop).Item("CSID") & Chr(34) & "," _
                    & Chr(34) & strParam & Chr(34) & ")"
                    strSetAnchorString = strAnchorString
                    enableDisableStyle = IIf(DataSet.Tables(0).Rows(intLoop).Item("RecEnable") = 1, "", "style='TEXT-DECORATION: line-through'")
                    dr = DataSet.Tables(0).Select("CSID='" & DataSet.Tables(0).Rows(intLoop).Item("CSID") & "'")
                    introwSpan = dr.Length
                    Response.Write("<tr>")
                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("Hdr_IIPoNO")) & "&nbsp;</a>")
                    Response.Write("</td>")

                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("Hdr_BuyerPoNo")) & "&nbsp;</a>")
                    Response.Write("</td>")

                    'MRP Ref
                    Response.Write("<td align=center valign=top  class='BorderRight BorderBottom'>")
                    Response.Write("<a class='AncHomePage' href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("MRPHdrID")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    'MRP Ref
                    Response.Write("<td  class='BorderRight BorderBottom' align=left valign=top>")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & DataSet.Tables(0).Rows(intLoop).Item("Activity") & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("<td  class='BorderRight BorderBottom' align=left valign=top>")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & Replace(Replace(DataSet.Tables(0).Rows(intLoop).Item("AddOnInfo"), Chr(10), ""), Chr(13), "<br>") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td class='BorderRight BorderBottom' align=left valign=top >")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("PO_ItemSetCode")) & "&nbsp;</a>")
                    Response.Write("</td>")

                    Response.Write("<td class='BorderRight BorderBottom' align='center' valign=top >")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("IntroCode")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRight BorderBottom' align=left valign=top >")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("ItemDescr")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRight BorderBottom' align=left valign=top >")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("ColorName")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("<td class='BorderRight BorderBottom' align=left valign=top >")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strSetAnchorString & "'>" & Trim(DataSet.Tables(0).Rows(intLoop).Item("SizeGroup")) & "&nbsp;</a>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If
            Next
            Response.Write("<tr><td colspan='11'  class='silver BorderPageBottom'>&nbsp;</td></tr>")
            Response.Write("</table>")

            ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If dt_31_36.Rows.Count > 0 Then intTotalPages = Val(dt_31_36.Rows.Count)
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, intTotalPages)
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14
        End Sub

        Public Sub FillGrid_01()
            Dim dr() As DataRow
            Dim sRowID_PO, sMRP_RowID, sAllValue, sAnchorStr, sMaterial_ID, sMaterial_Name, sCUnitName, sCUnitID, sPUnitID, sPUnitName As String
            Dim iFlag_Item, iRowCount, intStartRow, iMatType, iNumVal1, iNumVal2, iNumVal4 As Integer
            Dim Qty As Decimal = 0
            If IsNothing(dtHdr_01) Then Exit Sub

            If dtHdr_01.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24' >")
            Response.Write("<td valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>PO Number</td>")
            Response.Write("<td valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Buyer PO Number</td>")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Set Code</td>")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Item Code</td>")
            Response.Write("<td valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>MRP No.</td>")
            Response.Write("<td nowrap valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Select</td>")
            Response.Write("<td nowrap valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRight BorderRightWhite'>S.No</td>")
            Response.Write("<td nowrap valign=middle align=center width='15%' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Material Name</td>")
            Response.Write("<td nowrap valign=middle align=center width='5%' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Color</td>")
            Response.Write("<td nowrap valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Width</td>")

            Response.Write("<td nowrap valign=middle align=center width='1%' colspan='1' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Rate</td>")

            Response.Write("<td nowrap valign=middle align=center width='10%' colspan='2' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Qty</td>")

            Response.Write("</tr>")
            intStartRow = (intSelectedPage * intPageSize)

            For i = intStartRow To dtHdr_01.Rows.Count - 1
                If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                sRowID_PO = ""
                iFlag_Item = 0 : iRowCount = 0
                sRowID_PO = Trim(dtHdr_01.Rows(i).Item("PO_ID"))
                sMRP_RowID = Trim(dtHdr_01.Rows(i).Item("MRP_HdrID"))

                dr = dtDtl_01.Select("PO_ID='" & sRowID_PO & "' And MRP_HdrID='" & sMRP_RowID & "'")

                If dr.Length > 0 Then
                    For j = 0 To dr.Length - 1


                        iMatType = Val(dr(j).Item("Mat_Type"))
                        sMaterial_ID = Trim(dr(j).Item("CS_MaterialID"))
                        sMaterial_Name = Trim(dr(j).Item("Mat_MatDescr"))

                        sCUnitName = Trim(dr(j).Item("Mat_CUnit"))
                        sPUnitName = Trim(dr(j).Item("Mat_PUnit"))
                        sCUnitID = Trim(dr(j).Item("Mat_CUnitID"))
                        sPUnitID = Trim(dr(j).Item("Mat_PUnitID"))

                        iNumVal1 = Val(dr(j).Item("IsColor"))
                        iNumVal2 = Val(dr(j).Item("IsSize"))
                        iNumVal4 = Val(dr(j).Item("IsDate"))
                        Qty = Val(dr(j).Item("CS_RConsumQty"))
                      


                Response.Write("<tr>")
                If j = 0 Then
                    iRowCount = 0
                            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr(j).Item("PO_IIPoNO")) & "</td>")
                            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr(j).Item("PO_BuyerPONo")) & "</td>")
                            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr(j).Item("POItem_SetCode")) & "</td>")
                            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr(j).Item("Item_IntroCode")) & "</td>")
                            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(sMRP_RowID) & " </td>")
                    Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>")
                    Response.Write("<input type='checkbox' id='chkMain_" & i & "' name='chkMain_" & i & "' value='' onclick=OnAllCheckBoxSelect('chkSub_" & i & "','chk',this.checked,'hdMainChkCount_" & i & "',true) />")
                    Response.Write("<input type='hidden' id='hdMainChkCount_" & i & "' name='hdMainChkCount_" & i & "' value='" & Trim(dr.Length) & "' />")
                    Response.Write("</td>")
                    Response.Write("<td valign=middle colspan='7' align=center class='lightsilver BorderBottomSilver BorderTopSilver bold XXSmall BorderRight'></td>")
                    Response.Write("</tr>")
                    Response.Write("<tr>")
                            Response.Write("<td valign=middle colspan='5' align=center class='bold XXSmall BorderRight BorderBottomWhite'></td>")
                Else
                    iRowCount = iRowCount + 1
                            Response.Write("<td valign=middle colspan='5' align=center class='bold XXSmall BorderRight BorderBottomWhite'></td>")
                End If


                Response.Write("<td valign=middle colspan='1' align=center class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")



                        sAllValue = iMatType & "|" '0 Index Material Type
                        sAllValue &= Trim(dr(j).Item("MRP_CSID")) & "|" '1 CSID
                        sAllValue &= Trim(dr(j).Item("MRP_RMat_RowID")) & "|" '2 If Raw Mat Then Raw Material Table ID
                        sAllValue &= Trim(sMaterial_ID) & "|" '3 MaterialID
                        sAllValue &= Trim(sMaterial_Name) & "|" '4 Material Desc
                        sAllValue &= Trim(dr(j).Item("Mat_MatNo")) & "|" '5 Material No
                        sAllValue &= Val(iNumVal1) & "|" '6 IsColor
                        sAllValue &= Val(iNumVal2) & "|" '7 IsWidth
                        sAllValue &= Val(iNumVal4) & "|" '8 IsDate
                        sAllValue &= Trim(dr(j).Item("CS_ColorID")) & "|" '9 ColorID
                        sAllValue &= Trim(dr(j).Item("CS_ColorDs")) & "|" '10 ColorName
                        sAllValue &= Trim(dr(j).Item("CS_MatWidth")) & "|" '11 Width
                        sAllValue &= Val(Qty) & "|" '12 QTY
                        sAllValue &= Trim(sCUnitID) & "|" '13 ConsumUnitID
                        sAllValue &= Trim(sCUnitName) & "|" '14 ConsumUnit Name
                        sAllValue &= IIf(Trim(sPUnitID) <> "", Trim(sPUnitID), Trim(sCUnitID)) & "|" '15 PurUnitID
                        sAllValue &= Val(dr(j).Item("CS_Rate")) & "|" '16 Rate
                        sAllValue &= sMRP_RowID & "|" '17 MRP ID
                        sAllValue &= Trim(dr(j).Item("POItemDtlID"))  '18 MRP ID


                Response.Write("<input type='checkbox' id='chkSub_" & i & "_" & j & "' name='chkSub_" & i & "_" & j & "' value='" & Trim(sAllValue) & "' onchange=OnSingleCheckBoxSelect(this) />")
                Response.Write("<input type='hidden' id='hdSubValue_" & i & "_" & j & "' name='hdSubValue_" & i & "_" & j & "' value='" & Trim(sAllValue) & "' />")

                Response.Write("</td>")
                'JavascriptMethod
                sAnchorStr = "javascript:OnSelectSingle_VPOMRP_01(" & Chr(34) & Trim(sAllValue) & Chr(34) & ")"
                'JavascriptMethod

                Response.Write("<td valign=middle colspan='1' align=right class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & iRowCount + 1 & "</a>")
                Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                        Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(sMaterial_Name) & "" & IIf(iMatType > 0, "(Raw Material)", "") & "</a>")
                Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                        Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr(j).Item("CS_ColorDs")) & "</a>")
                Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                        Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr(j).Item("CS_MatWidth")) & "</a>")
                Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val(dr(j).Item("CS_Rate")) & "</a>")
                Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=right class='bold XXSmall BorderTop BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val(Qty) & "</a>")
                Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(sCUnitName) & "</a>")
                Response.Write("</td>")



                Response.Write("</tr>")

            Next
                    Response.Write("<input type='hidden' id='hdMainChkCount' name='hdMainChkCount' value='" & Trim(i) & "' />")
                End If

            Next
            Response.Write("<tr><td colspan='13'  class='silver BorderPageBottom'>&nbsp;</td></tr>")
            Response.Write("</table>")

            ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If dtHdr_01.Rows.Count > 0 Then intTotalPages = Val(dtHdr_01.Rows.Count)
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, intTotalPages)
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14
        End Sub

        Public Sub FillGrid_11()
            Dim dr(), dr_F(), dr_RM() As DataRow
            Dim sPO_RowID, sMRP_RowID, sCS_RawMat_ID, sAnchorStr As String
            Dim iRowCount, PagingCount, intStartRow, iRMSNo As Integer
            Dim blnRMFlag As Boolean
            If IsNothing(dt_11) Then Exit Sub

            If dt_11.Rows.Count < 1 Then Exit Sub

            Dim DtDistinct_PO As DataTable = dt_11.DefaultView.ToTable(True, "PO_RowID", "PO_IIPoNO", "PO_BuyerPONo", "MRP_RowID", "PO_ItemSetCode", "Item_IntroCode")

            Dim DtDistinct_CS As DataTable = dt_11.DefaultView.ToTable(True, "PO_RowID", "PO_IIPoNO", "Item_IntroCode", "MRP_RowID", "CS_RowID", "CS_MatID", "Mat_Name", "Mat_Qty", "Mat_ColorDS", "Mat_Width")



            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24' >")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>PO Temp No</td>")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Buyer PO No</td>")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Set Code</td>")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Item Code</td>")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>MRP No.</td>")

            Response.Write("<td nowrap valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Select</td>")

            Response.Write("<td nowrap valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRight BorderRightWhite'>S.No</td>")
            Response.Write("<td nowrap valign=middle align=center width='5%' colspan='1' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Material Name</td>")
            Response.Write("<td nowrap valign=middle align=center width='5%' colspan='1' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Color</td>")
            Response.Write("<td nowrap valign=middle align=center width='5%' colspan='1' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Width</td>")
            Response.Write("<td nowrap valign=middle align=center width='5%' colspan='1' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Qty</td>")
            Response.Write("<td nowrap valign=middle align=center width='20%' colspan='4' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Input Material</td>")



            Response.Write("</tr>")
            PagingCount = 0
            iRMSNo = 0


            intStartRow = (intSelectedPage * intPageSize)


            For i = intStartRow To DtDistinct_PO.Rows.Count - 1
                If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                sMRP_RowID = Trim(DtDistinct_PO.Rows(i).Item("MRP_RowID"))
                Response.Write("<tr>")
                Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(DtDistinct_PO.Rows(i)("PO_IIPoNO")) & "</td>")
                Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(DtDistinct_PO.Rows(i)("PO_BuyerPONo")) & "</td>")
                Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(DtDistinct_PO.Rows(i).Item("PO_ItemSetCode")) & "</td>")
                Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(DtDistinct_PO.Rows(i).Item("Item_IntroCode")) & "</td>")
                Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(sMRP_RowID) & " </td>")
                Response.Write("<td valign=middle colspan='9' align=center class='lightsilver BorderBottomSilver BorderTopSilver bold XXSmall BorderRight'></td>")
                Response.Write("</tr>")

                dr = DtDistinct_CS.Select("MRP_RowID='" & sMRP_RowID & "'")
                iRowCount = 0
                For j = 0 To dr.Length - 1
                    Response.Write("<tr>")
                    sAnchorStr = "javascript:OnSelect_VPOMRP_11(" & Chr(34) & Trim(dr(j).Item("CS_RowID")) & Chr(34) & ")"
                    Response.Write("<td valign=middle colspan='5' align=center class='bold XXSmall BorderRight BorderBottomWhite'></td>")


                    Response.Write("<td valign=middle colspan='1' align=center class='bold XXSmall BorderRight BorderBottomWhite'>")
                    Response.Write("<input type='checkbox' id='chkMain_" & j & "' name='chkMain_" & j & "' value='' onclick=javascript:MultipleOnSelect_VPOMRP_11(this," & Chr(34) & Trim(dr(j).Item("CS_RowID")) & Chr(34) & ") />")
                    Response.Write("</td>")

                    Response.Write("<td valign=middle colspan='1' align=center class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                    Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & j + 1 & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                    Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr(j).Item("Mat_Name")) & "</a>")
                    Response.Write("</td>")

                    Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                    Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr(j).Item("Mat_ColorDS")) & "</a>")
                    Response.Write("</td>")

                    Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                    Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr(j).Item("Mat_Width")) & "</a>")
                    Response.Write("</td>")

                    'Mat_Width
                    Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                    Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val(dr(j).Item("Mat_Qty")) & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td valign=middle colspan='5' align='left' class='BorderTopSilver bold XXSmall BorderRight'>")
                    dr_RM = dt_11.Select("CS_RowID='" & Trim(dr(j).Item("CS_RowID")) & "'")
                    If dr_RM.Length > 0 Then
                        Response.Write("<table  cellSpacing='0' cellPadding='0' width='100%' border='0'>")
                        sCS_RawMat_ID = "" : iRMSNo = 0
                        For RM = 0 To dr_RM.Length - 1
                            If sCS_RawMat_ID <> Trim(dr_RM(RM).Item("RM_RowID")) Then blnRMFlag = True
                            sCS_RawMat_ID = Trim(dr_RM(RM).Item("RM_RowID"))
                            If blnRMFlag Then iRMSNo += 1
                            Response.Write("<tr height='22'>")
                            Response.Write("<td class='" & IIf(RM > 0, "BorderTop", "") & " BorderRight' width='5%' align='left'>" & IIf(blnRMFlag, iRMSNo & ".", "") & "</td>")
                            Response.Write("<td class='" & IIf(RM > 0, "BorderTop", "") & " BorderRight' width='20%' align='left'>" & IIf(blnRMFlag, Trim(dr_RM(RM).Item("RMat_Name")), "") & "</td>")
                            Response.Write("<td class='" & IIf(RM > 0, "BorderTop", "") & " BorderRight' width='10%' align='left'>" & IIf(blnRMFlag, Val(dr_RM(RM).Item("RMat_ReqTotalQty")), "") & "</td>")
                            Response.Write("<td class='" & IIf(RM > 0, "BorderTop", "") & "' align='left'>")
                            Response.Write(Trim(dr_RM(RM).Item("PR_ProcessName")))
                            Response.Write("</td>")
                            Response.Write("</tr>")
                            If blnRMFlag Then blnRMFlag = False
                        Next
                        Response.Write("</table>")
                    End If
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Next
                'sCS_RowID = "" : iRowCount = 0
                'sPO_RowID = Trim(DtDistinct_PO.Rows(i).Item("PO_RowID"))
                'sMRP_RowID = Trim(DtDistinct_PO.Rows(i).Item("MRP_RowID"))
                'dr = DtDistinct_CS.Select("PO_RowID='" & sPO_RowID & "' And MRP_RowID='" & sMRP_RowID & "'")
                'For j = 0 To dr.Length - 1
                '    If sMRP_RowID = Trim(dr(j).Item("MRP_RowID")) And iRowCount = 0 Then
                '        iRowCount = 1
                '        sCS_RowID = Trim(dr(j).Item("CS_RowID"))
                '        Response.Write("<tr>")
                '        Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr(j)("PO_IIPoNO")) & "</td>")
                '        Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr(j).Item("Item_IntroCode")) & "</td>")
                '        Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(sMRP_RowID) & " </td>")
                '        Response.Write("<td valign=middle colspan='8' align=center class='lightsilver BorderBottomSilver BorderTopSilver bold XXSmall BorderRight'></td>")
                '        Response.Write("</tr>")
                '    Else
                '        Response.Write("<tr>")
                '        Response.Write("<td valign=middle colspan='3' align=center class='bold XXSmall BorderRight BorderBottomWhite'></td>")
                '        Response.Write("<td valign=middle colspan='8' align=center class='lightsilver BorderBottomSilver BorderTopSilver bold XXSmall BorderRight'></td>")
                '        Response.Write("</tr>")
                '    End If

                ' Next
                'sCS_RowID = ""
                'For j = 0 To dr.Length - 1
                '    sCS_RowID = Trim(dr(j).Item("CS_RowID"))

                '    dr_F = dt_11.Select("PO_RowID='" & sPO_RowID & "' And MRP_RowID='" & sMRP_RowID & "' And CS_RowID='" & sCS_RowID & "' ")
                '    If dr_F.Length > 0 Then
                '        Response.Write("<tr>")
                '        If j = 0 Then
                '            iRowCount = 0
                '            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr_F(0)("PO_IIPoNO")) & "</td>")
                '            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & Trim(dr_F(0).Item("Item_IntroCode")) & "</td>")
                '            Response.Write("<td valign=middle colspan='1' align=center class='BorderBottomSilver BorderTopSilver lightsilver bold XXSmall BorderRight'>" & FrontObject.removeZeros(Trim(sMRP_RowID), 3) & " </td>")
                '            Response.Write("<td valign=middle colspan='8' align=center class='lightsilver BorderBottomSilver BorderTopSilver bold XXSmall BorderRight'></td>")
                '            Response.Write("</tr>")
                '            Response.Write("<tr>")
                '            Response.Write("<td valign=middle colspan='3' align=center class='bold XXSmall BorderRight BorderBottomWhite'></td>")
                '        Else
                '            iRowCount = iRowCount + 1
                '            Response.Write("<td valign=middle colspan='3' align=center class='bold XXSmall BorderRight BorderBottomWhite'></td>")
                '        End If


                '        ' sAnchorStr = "javascript:OnSelect_VPOMRP_11(" & Chr(34) & Trim(sCS_RowID) & Chr(34) & "," & Chr(34) & Trim(strOptionID) & Chr(34) & "," & Chr(34) & Trim(VPO_RowID) & Chr(34) & ")"

                '        Response.Write("<td valign=middle colspan='1' align=center class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                '        Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & iRowCount + 1 & "</a>")
                '        Response.Write("</td>")

                '        Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                '        Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr_F(0).Item("Mat_Name")) & "</a>")
                '        Response.Write("</td>")

                '        Response.Write("<td valign=middle colspan='1' align=right class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                '        Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val(dr_F(dr_F.Length - 1).Item("Mat_Name")) & "</a>")
                '        Response.Write("</td>")

                '        Response.Write("<td valign=middle colspan='6' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")

                '        Response.Write("<table>")
                '        For k = 0 To dr_F.Length - 1
                '            Response.Write(" " & k + 1 & "." & Trim(dr_F(k).Item("PR_ProcessName")) & " </br> ")
                '        Next
                '        Response.Write("</table>")
                '        Response.Write("</td>")

                'Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                'Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr_F(0).Item("Mat_Name")) & "</a>")
                'Response.Write("</td>")
                'Response.Write("<td valign=middle colspan='1' align=right class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                'Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val(dr_F(dr_F.Length - 1).Item("PR_TOutQty")) & "</a>")
                'Response.Write("</td>")
                'Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                'Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr_F(dr_F.Length - 1).Item("Mat_CUnitName")) & "</a>")
                'Response.Write("</td>")


                'Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                'Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr_F(0).Item("RMat_Name")) & "</a>")
                'Response.Write("</td>")
                'Response.Write("<td valign=middle colspan='1' align=right class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                'Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val(dr_F(dr_F.Length - 1).Item("PR_TInputQty")) & "</a>")
                'Response.Write("</td>")
                'Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                'Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dr_F(dr_F.Length - 1).Item("RMat_CUnitName")) & "</a>")
                'Response.Write("</td>")



                'Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                'For k = 0 To dr_F.Length - 1
                '    Response.Write(" " & k + 1 & "." & Trim(dr_F(k).Item("PR_ProcessName")) & " </br> ")
                'Next
                'Response.Write("</td>")



                ' Response.Write("</tr>")


                ' End If
                'Next




            Next


            Response.Write("<tr><td colspan='14'  class='silver BorderPageBottom'>&nbsp;</td></tr>")
            Response.Write("</table>")


            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If DtDistinct_PO.Rows.Count > 0 Then intTotalPages = Val(DtDistinct_PO.Rows.Count)
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, intTotalPages)
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
        End Sub

        Public Sub FillGrid_01_1()
            Dim dr() As DataRow
            Dim sRowID_PO, sMRP_RowID, sAllValue, sAnchorStr, sMaterial_ID, sMaterial_Name, sCUnitName, sCUnitID, sPUnitID, sPUnitName As String
            Dim iFlag_Item, iRowCount, intStartRow, iMatType, iNumVal1, iNumVal2, iNumVal4 As Integer
            Dim Qty As Decimal = 0
            If IsNothing(dtHdr_01) Then Exit Sub

            If dtHdr_01.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0' ID='TBL_01_1' name='TBL_01_1'>")
            Response.Write("<tr class='silver' height='24' >")
            Response.Write("<td valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'><input type='checkbox' id='chkMain' name='chkMain' value='' onclick=javascript:CHKALL()  /></td>")
            Response.Write("<td valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>S.No</td>")
            Response.Write("<td valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Buyer PO Number</td>")
            Response.Write("<td valign=middle align=center width='10%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>Item No</td>")
            Response.Write("<td valign=middle align=center width='1%' class='BorderTopSilver silver Bold XXSmall  BorderBottomSilver BorderRight BorderRightWhite'>MRP No.</td>")
            Response.Write("<td nowrap valign=middle align=center width='15%' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Material Name</td>")
            Response.Write("<td nowrap valign=middle align=center width='5%' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>TConsumQty</td>")
            Response.Write("<td nowrap valign=middle align=center width='1%' colspan='1' class='BorderTopSilver silver Bold XXSmall BorderBottomSilver BorderRightWhite'>Rate</td>")
            Response.Write("</tr>")
            intStartRow = (intSelectedPage * intPageSize)

            For i = intStartRow To dtHdr_01.Rows.Count - 1
                If i >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                sAnchorStr = "javascript:OnSelectSingle_VPOMRP_01(" & Chr(34) & Trim(dtHdr_01.Rows(i)("ReturnValues")) & Chr(34) & ")"

                Response.Write("<td valign=middle colspan='1' align=center class='bold XXSmall BorderRight BorderBottomWhite BorderTop'>")
                Response.Write("<input type='checkbox' id='chkMain_" & i + 1 & "' name='chkMain_" & i + 1 & "' value='" & Trim(dtHdr_01.Rows(i)("ReturnValues")) & "'  />")
                Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=right class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'>" & i + 1 & "</a>")
                        Response.Write("</td>")

                        Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dtHdr_01.Rows(i)("BuyerPONo")) & "</a>")
                        Response.Write("</td>")

                        Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dtHdr_01.Rows(i)("ItemNo")) & "</a>")
                        Response.Write("</td>")

                        Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dtHdr_01.Rows(i)("MRP")) & "</a>")
                        Response.Write("</td>")

                        Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Trim(dtHdr_01.Rows(i)("MaterialName")) & "</a>")
                        Response.Write("</td>")

                Response.Write("<td valign=middle colspan='1' align=right class='bold XXSmall BorderTop BorderBottomWhite BorderRight'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val((dtHdr_01.Rows(i)("TConsumQty"))) & "</a>")
                        Response.Write("</td>")

                        Response.Write("<td valign=middle colspan='1' align=left class='bold XXSmall BorderTop BorderRight BorderBottomWhite'>")
                Response.Write("<a class='AncHomePage'  href='" & sAnchorStr & "'>" & Val((dtHdr_01.Rows(i)("Rate"))) & "</a>")
                        Response.Write("</td>")



                Response.Write("</tr>")

            Next
            Response.Write("<tr><td colspan='13'  class='silver BorderPageBottom'>&nbsp;</td></tr>")
            Response.Write("</table>")

            ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If dtHdr_01.Rows.Count > 0 Then intTotalPages = Val(dtHdr_01.Rows.Count)
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, intTotalPages)
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 20 Nov,14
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
