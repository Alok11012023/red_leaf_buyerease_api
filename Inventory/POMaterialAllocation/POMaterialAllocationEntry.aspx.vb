
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class POMaterialAllocationEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dr_AllocatedMat(), dr_PendingMRP() As DataRow
        Public dtFormConfig, dtHdr, dtItemDtl, dtItemMaterial, dtMaterialType, dtItemMRPMaterial, dt_POItemMRPList, dt_POMRPData As DataTable
        Public strDescr, strRemoveStatus, strOptionID, strHdr_pRowID, sQuery, strAuditLog, sMaterialTypeString As String
        Public blnRefresh, blnShowCommercialInfo, blnAdd, blnEdit, blnView, blnClose, blnReady, blnRework, blnDelete, blnCancel, blnHold, blnApprove, blnRelease, blnDeallocate As Boolean
        Public intCloseMe, intMode, intDtFormat, iAllocateMat As Integer
        Public intExShowNoShow As FrontCommon.FormContentShow
        Public sFinYearID, sCompanyID, sStoreName, sStoreID, sAllocationCancelID, sAllocationCancelMsg, sAllocation_Status, sAllocation_No, sAllocation_Date, sPO_RowID, sPO_Number, sPO_TempNo, sPO_BuyerNo, sPO_RDate, sPO_BuyerDate, sPO_Company, sPO_CompanyID, sPO_Customer, sPO_Vendor, sPO_Division, sPO_LR, sPO_MR, sPO_Buyer As String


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

#Region "Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(POMaterialAllocationEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            'Query String Param
            strOptionID = Trim(Request("OptionID"))
            intMode = Val(Request("intMode"))
            strHdr_pRowID = Trim(Request("pRowID"))
            'Query String Param

            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")

            If intMode > 0 And strHdr_pRowID <> "" Then If Not LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            FillItemType()
            ErrorCode2Msg()
            strDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~41~01")
            Me.Title = strDescr
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("POMATERIALALLOCATIONENTRY")
            ' ----- Build Client Side Script -----------------------------------
            BuildClientSideScript()
            ' ------------------------------------------------------------------

            CheckMode()

            BuildDocMenu()
        End Sub
#End Region

#Region "Load Data"
        Protected Function LoadData() As Boolean
            sQuery = "Select Hdr.pRowID,dbo.CDate(Hdr.AllocationDate) As AllocationDate,Hdr.Status  As AllocationStatus,Isnull(Hdr.CancelReason,'') As CancelReason,Isnull(Hdr.CancelID,'') As CancelID,Hdr.POHdrID,Isnull(IIAllocationNo,'') As IIAllocationNo,Hdr.recAddDt,Isnull(Hdr.StoreID,'') As StoreID,Isnull(Place.MainDescr,'') As StoreName, "
            sQuery &= "Isnull(POHdr.IIPONo,'') as IIPONo,dbo.CDate(ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate)) AS BuyerPO_Date,dbo.CDate(POHdr.ReciptDate) As Recipt_Date,"
            sQuery &= "Isnull(Co.DisplayName,'') As CompanyName,Isnull(POHdr.CompanyID,'') As CompanyID,POHdr.Status As POStatus,"
            sQuery &= "Isnull(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo,"
            sQuery &= "ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(c.DisplayName,'') As Customer, ISNULL(Dept.MainDescr,'') as Department,ISNULL(POHdr.VendorID,'') As VendorID,ISNULL(v.DisplayName,'') As Vendor,"
            sQuery &= " ISNULL(POHdr.BuyerID,'') As BuyerID,ISNULL(b.DisplayName,'') As Buyer,ISNULL(Team.TeamDescr,'') as Team, ISNULL(POHdr.MRTeam,'') As MRTeam,ISNULL(umMR.UserName,'') as MR, "
            sQuery &= "ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR,"
            If CommonFxn.User.ContactType > 0 Then          ' Customer / Vendor
                sQuery &= " 1 As TeamMode "
            Else
                sQuery &= " ISNULL((Select Count(*) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' Or UserTeams.SubTeamID = POHdr.LRID) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),0) As TeamMode "
            End If
            sQuery &= " from POMaterialAllocationHdr hdr"
            sQuery &= " Left Join GenMst Place On Place.pGenRowID = hdr.StoreID And Place.GenID='445'"
            sQuery &= " Inner Join PoHdr on PoHdr.pRowID=Hdr.POHdrID "
            sQuery &= " INNER JOIN AssoHeader c on c.pRowID = POHdr.CustomerID"
            sQuery &= " INNER JOIN AssoHeader v on v.pRowID = POHdr.VendorID"
            sQuery &= " Left JOIN AssoHeader b on b.pRowID = POHdr.BuyerID"
            sQuery &= " Left JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID"
            sQuery &= " LEFT JOIN AssoDepartment BuyDept On BuyDept.AssoMainID = c.AssociateTypeID And BuyDept.AssoID = c.pRowID And BuyDept.pRowID = POHdr.DeptID "
            sQuery &= " LEFT JOIN GenMst Dept On Dept.pGenRowID = BuyDept.DeptID"
            sQuery &= " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID"
            sQuery &= " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam"
            sQuery &= " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID"
            sQuery &= " Where hdr.recEnable=1 And hdr.pRowID='" & strHdr_pRowID & "'"

            sQuery &= "          " & Chr(253) & "            "
            sQuery &= " Select "
            sQuery &= " Hdr.POID As PO_RowID,Hdr.pRowID As H_RowID,Hdr.ItemSet As H_ItemSet,"
            sQuery &= " Dtl.pRowID As D_RowID,Dtl.ItemID As D_ItemID,Dtl.OrderQty As D_OrderQty,"
            sQuery &= " ISNULL(Itm.ItemDescr,'') As I_Particulars "
            sQuery &= ""
            sQuery &= " from POItemDtl Dtl "
            sQuery &= " Inner Join POItemHdr Hdr on Hdr.pRowID=Dtl.POItemHdrID "
            sQuery &= " Left Join ItemMst Itm On Itm.pRowID = Dtl.ItemID "
            sQuery &= " Where Dtl.recEnable=1 And  Hdr.recEnable=1 "
            sQuery &= " And hdr.pRowID='" & sPO_RowID & "' "

            DataSet = CommonFxn.GetData(sQuery)
            dtHdr = DataSet.Tables(0)

            If dtHdr.Rows.Count < 1 Then Return False


            sPO_CompanyID = Trim(dtHdr.Rows(0).Item("CompanyID"))
            sPO_RowID = Trim(dtHdr.Rows(0).Item("POHdrID"))
            sPO_Company = Trim(dtHdr.Rows(0).Item("CompanyName"))
            sPO_TempNo = Trim(dtHdr.Rows(0).Item("IIPONo"))
            sPO_RDate = Trim(dtHdr.Rows(0).Item("Recipt_Date"))
            sPO_BuyerDate = Trim(dtHdr.Rows(0).Item("BuyerPO_Date"))
            sPO_Customer = Trim(dtHdr.Rows(0).Item("Customer"))
            sPO_Division = Trim(dtHdr.Rows(0).Item("Team"))
            sPO_LR = Trim(dtHdr.Rows(0).Item("LR"))
            sPO_MR = Trim(dtHdr.Rows(0).Item("MR"))
            sPO_Vendor = Trim(dtHdr.Rows(0).Item("Vendor"))
            sPO_BuyerNo = Trim(dtHdr.Rows(0).Item("BuyerPONo"))
            sPO_Buyer = Trim(dtHdr.Rows(0).Item("Buyer"))
            sAllocation_Date = Trim(dtHdr.Rows(0).Item("AllocationDate"))
            sAllocation_Status = Trim(dtHdr.Rows(0).Item("AllocationStatus"))
            sAllocation_No = Trim(dtHdr.Rows(0).Item("IIAllocationNo"))
            sPO_Number = IIf(sPO_BuyerNo <> "", sPO_BuyerNo, sPO_TempNo)
            sAllocationCancelID = Trim(dtHdr.Rows(0).Item("CancelID"))
            sAllocationCancelMsg = Trim(dtHdr.Rows(0).Item("CancelReason"))

            sStoreID = Trim(dtHdr.Rows(0).Item("StoreID"))
            sStoreName = Trim(dtHdr.Rows(0).Item("StoreName"))
            'sPO_Number = Trim(dtHdr.Rows(0).Item("POHdrID"))
            'sPO_Customer = Trim(dtHdr.Rows(0).Item("POHdrID"))
            'sPO_Customer = Trim(dtHdr.Rows(0).Item("POHdrID"))
            LoadItemData(sPO_RowID)
            Return True
        End Function

        Protected Function LoadItemData(ByVal sPOHdrID As String) As Boolean
            sFinYearID = CommonFxn.GetFiscalYear().Item("FiscalYearID")



            sQuery = "Select Isnull(MRP.pRowID,'') As MRP_RowID,Isnull(ADtl.POMRPCSID,'') As MRP_CSRowID,Isnull(POMRPID,'') As NEW_MRPID,Isnull(POMRPRWID,'') As POMRPRWID,"
            sQuery &= " ADtl.pRowID As RowID,ADtl.MaterialID,Isnull(ADtl.MatReqQty,0) As MatReqQty,Isnull(ADtl.MatAllocateQty,0) As MatAllocateQty,ADtl.POMatAllocationHdrID, "
            sQuery &= " (Case When Isnull(ADtl.CUnitID,'')='' Then Isnull(Mst.PurchUnitID,'') Else Isnull(ADtl.CUnitID,'') End) As Mat_ReqQtyCUnitID,Isnull(ADtl.AUnitID,'') As Mat_AUnitID,Isnull(ADtl.ColorID,'') As Mat_ColorID,Isnull(MColor.MainDescr,'') As Mat_ColorDS,Isnull(ADtl.SizeID,'') As Mat_Width, "
            sQuery &= " Dtl.pRowID As D_RowID,Dtl.ItemID As D_ItemID,Dtl.OrderQty As D_OrderQty, "
            sQuery &= " Mst.ItemTypeID As Mat_TypeID,Isnull(Mst.ItemNo,'') As Mat_No,Isnull(Mst.CategoryID,'') As Mat_CatID,Isnull(Mst.ItemDescr,'') As Mat_Descr,IsNull(Mst.Numval1,0) As Mat_IsColor,IsNull(Mst.Numval2,0) As Mat_IsWidth, "
            sQuery &= " Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As I_ItemNo,Isnull(LTRIM(RTRIM(Itm.ItemDescr)),'') As I_ItemDescr, "
            sQuery &= "Isnull(ADtl.MatAddType,0) As MatAddType,"
            sQuery &= "(Select dbo.StockInHand(0,'" & sPO_CompanyID & "','" & sFinYearID & "','" & sStoreID & "',ADtl.MaterialID,Isnull(ADtl.ColorID,''),'',Getdate())) As InHandStock, Isnull(Mst.PurchUnitID,'') As InHandStockUnitID,Isnull(GMst.MainDescr,'') As InHandStockUnitDS,"
            sQuery &= " 1 As IsSelected,Isnull(ADtl.MRPStatus,0) As MRPStatus,Isnull(ADtl.MatStatus,0) As MatStatus,ADtl.MatAllocateDt,ADtl.MatDeAllocateDt,ADtl.MatReleaseDt,Isnull(MRP.MRPMatAllocationStatus,0) As MRPMatAllocationStatus, "
            sQuery &= " ADtl.MatRate "
            sQuery &= " from POMaterialAllocationDtl ADtl "
            sQuery &= " Inner Join ItemMst Itm On Itm.pRowID = ADtl.ItemID"
            sQuery &= " Inner Join POItemDtl Dtl on Dtl.pRowID=ADtl.POItemDtlID"
            sQuery &= " Inner Join POItemHdr Hdr on Hdr.pRowID=Dtl.POItemHdrID"
            sQuery &= " Left Join vWMaterialMst Mst On Mst.pRowID=ADtl.MaterialID"
            sQuery &= " Left Join GenMst MColor On MColor.pGenRowID=ADtl.ColorID And MColor.GenID='010' "
            sQuery &= " Left Join GenMst GMst On GMst.pGenRowID=Isnull(Mst.PurchUnitID,'') And GMst.GenID='050' "
            sQuery &= " Left Join POMRPCostSheet MRPCS on MRPCS.pRowID=ADtl.POMRPCSID "
            sQuery &= " Left Join POMRPHdr MRP on MRP.pRowID=MRPCS.POMRPHdrID"
            sQuery &= " Where ADtl.POMatAllocationHdrID='" & strHdr_pRowID & "' And ADtl.RecEnable=1 Order By MRP.pRowID"

            sQuery &= "          " & Chr(253) & "            "

            sQuery &= " Select  Dtl.pRowID As D_RowID,"
            sQuery &= " Isnull(MRP.pRowID,'') As MRPID, Isnull(MRP.Status,0) As MRPStatus, "
            sQuery &= " Dtl.pRowID As D_RowID,Dtl.ItemID As D_ItemID,Dtl.OrderQty As D_OrderQty,"
            sQuery &= " ISNULL(Itm.ItemDescr,'') As I_Particulars,Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As I_ItemNo,"
            sQuery &= "   (Select Count(*) from POMaterialAllocationDtl Where POMRPID=Isnull(MRP.pRowID,'') And recEnable=1 And POMatAllocationHdrID='" & strHdr_pRowID & "') As IsMRPExist, "
            sQuery &= "   (Select Count(*) from POMaterialAllocationDtl Where POMRPID=Isnull(MRP.pRowID,'') And recEnable=1 And Isnull(MatStatus,0)=1 And POMatAllocationHdrID='" & strHdr_pRowID & "') As IsPending, "
            sQuery &= "   (Select Count(*) from POMaterialAllocationDtl Where POMRPID=Isnull(MRP.pRowID,'') And recEnable=1 And Isnull(MatStatus,0)=1 And POMatAllocationHdrID='" & strHdr_pRowID & "') As IsAllocate, "
            sQuery &= "   (Select Count(*) from POMaterialAllocationDtl Where POMRPID=Isnull(MRP.pRowID,'') And recEnable=1 And Isnull(MatStatus,0)=1 And POMatAllocationHdrID='" & strHdr_pRowID & "') As IsRelease, "
            sQuery &= "   (Select Count(*) from POMaterialAllocationDtl Where POMRPID=Isnull(MRP.pRowID,'') And recEnable=1 And Isnull(MatStatus,0)=1 And POMatAllocationHdrID='" & strHdr_pRowID & "') As IsDeallocate "
            sQuery &= " from POItemDtl Dtl "
            sQuery &= " Left Join POItemHdr Hdr on Hdr.pRowID=Dtl.POItemHdrID "
            sQuery &= " Left Join ItemMst Itm On Itm.pRowID = Dtl.ItemID "
            sQuery &= " Left Join POMRPHdr MRP on MRP.POItemDtlID=Dtl.pRowID"
            sQuery &= " Where Dtl.recEnable=1 And  Hdr.recEnable=1  And hdr.POID='" & sPOHdrID & "' Order by Isnull(MRP.Status,0) Desc "
         

            sQuery &= "          " & Chr(253) & "            "

            sQuery &= "Select 0 As Mat_Type,Mst.ItemTypeID, "
            sQuery &= "MRP.pRowID As MRP_ID,CS.pRowID As CS_RowID,RW.pRowID As RW_RowID, "
            sQuery &= "RW.RMaterialID As Mat_ID,Isnull(Mst.ItemDescr,'') As Mat_Descr,Isnull(RW.CUnitID,'') As CUnitID, "
            sQuery &= "Isnull(RW.ColorID,'') As Mat_ColorID,Isnull(Color.MainDescr,'') As Mat_ColorDS,Isnull(RW.Width,'') As Mat_Width,Isnull(RW.ReqTotalQty,0) As Mat_Qty, "
            sQuery &= "(Case When Isnull(ADTL.pRowID,'')='' Then 0 Else 1 End) ExitsFlag,Mst.Numval1 As IsColor,Mst.Numval2 As IsWidth,Isnull(Mst.CategoryID,'') As Mat_CatID,  "
            sQuery &= "(Select dbo.StockInHand(0,'" & sPO_CompanyID & "','" & sFinYearID & "','" & sStoreID & "',RW.RMaterialID,Isnull(RW.ColorID,''),'',Getdate())) As InHandStock,Isnull(Mst.PurchUnitID,'') As InHandStockUnitID,Isnull(GMstUnit.MainDescr,'') As InHandStockUnitDS "
            sQuery &= "from POMRPRawMaterial RW "
            sQuery &= "Inner Join POMRPCostSheet CS on CS.pRowID=RW.POMRPCSID "
            sQuery &= "Left Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID "
            sQuery &= "Left Join vwMaterialMst Mst on Mst.pRowID=RW.RMaterialID "
            sQuery &= "Left Join GenMst Color On Color.pGenRowID=Isnull(RW.ColorID,'') And Color.GenID='010' "
            sQuery &= "Left Join GenMst GMstUnit On GMstUnit.pGenRowID=Mst.PurchUnitID And GMstUnit.GenID='050' "
            sQuery &= "Left Join POMaterialAllocationDtl ADTL on Isnull(ADTL.POMRPRWID,'')=RW.pRowID  "
            sQuery &= " Where CS.Buy=1  And CS.recEnable=1  And RW.recEnable=1 And  MRP.POItemDtlID In ( "
            sQuery &= " Select IDTl.pRowID from POItemDtl IDTl  Inner Join POItemHdr IHdr on IHdr.pRowID=IDTl.POItemHdrID Where IHdr.POID='" & sPOHdrID & "')"

            sQuery &= " Union All "

            sQuery &= "Select 1 As Mat_Type,Mst.ItemTypeID, "
            sQuery &= "MRP.pRowID As MRP_ID,CS.pRowID As CS_RowID,'' As RW_RowID, "
            sQuery &= "CS.MaterialID As Mat_ID,Isnull(Mst.ItemDescr,'') As Mat_Descr,Isnull(CS.CUnitID,'') As CUnitID, "
            sQuery &= "Isnull(CS.ColorID,'') As Mat_ColorID,Isnull(Color.MainDescr,'') As Mat_ColorDS,Isnull(CS.MaterialWidth,'') As Mat_Width,Isnull(TotalConsumptionQty,0) As Mat_Qty, "
            sQuery &= "(Case When Isnull(ADTL.pRowID,'')='' Then 0 Else 1 End) ExitsFlag,Mst.Numval1 As IsColor,Mst.Numval2 As IsWidth,Isnull(Mst.CategoryID,'') As Mat_CatID,  "
            sQuery &= "(Select dbo.StockInHand(0,'" & sPO_CompanyID & "','" & sFinYearID & "','" & sStoreID & "',CS.MaterialID,Isnull(CS.ColorID,''),'',Getdate())) As InHandStock,Isnull(Mst.PurchUnitID,'') As InHandStockUnitID,Isnull(GMstUnit.MainDescr,'') As InHandStockUnitDS "
            sQuery &= "from POMRPCostSheet CS "
            sQuery &= "Left Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID "
            sQuery &= "Left Join vwMaterialMst Mst on Mst.pRowID=CS.MaterialID "
            sQuery &= "Left Join POMaterialAllocationDtl ADTL on Isnull(ADTL.POMRPCSID,'')=CS.pRowID   "
            sQuery &= "Left Join GenMst Color On Color.pGenRowID=Isnull(CS.ColorID,'') And Color.GenID='010' "
            sQuery &= "Left Join GenMst GMstUnit On GMstUnit.pGenRowID=Mst.PurchUnitID And GMstUnit.GenID='050' "
            sQuery &= "Where  ComponentType=1 And Buy=0  And CS.recEnable=1 "
            sQuery &= " And MRP.POItemDtlID In ( Select IDTl.pRowID from POItemDtl IDTl  Inner Join POItemHdr IHdr on IHdr.pRowID=IDTl.POItemHdrID Where IHdr.POID='" & sPOHdrID & "')"
            DataSet = CommonFxn.GetData(sQuery)


            dt_POItemMRPList = DataSet.Tables(1)
            dtItemMaterial = DataSet.Tables(0)
            dt_POMRPData = DataSet.Tables(2)
            dr_AllocatedMat = dt_POItemMRPList.Select("IsAllocate>0")
            dr_PendingMRP = dt_POItemMRPList.Select("IsMRPExist = 0 ")
            Return True
        End Function

        Private Sub FillItemType()
            Dim strSql As String
            strSql = " Select DISTINCT sDt.MainID, sDt.MainDescr " & _
                        " From SysData22 sDt  " & _
                        " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' " & _
                        "       And OptionID = '301068000' " & _
                        "       And ur.ExtraParam = sDt.MainID " & _
                        " Where sDt.GenID='03' " & _
                        " Order by sDt.MainID "
            Dataset = CommonFxn.GetData(strSql)
            dtMaterialType = DataSet.Tables(0)
            sMaterialTypeString = ""
            If dtMaterialType.Rows.Count > 0 Then
                For Mat = 0 To dtMaterialType.Rows.Count - 1
                    If sMaterialTypeString <> "" Then sMaterialTypeString &= "~"
                    sMaterialTypeString &= Trim(dtMaterialType.Rows(Mat).Item("MainID"))
                Next
            End If

        End Sub

        Protected Function LoadPOItemCostSheet(ByVal sPOHdrID As String) As Boolean
            sQuery = "  "
            sQuery &= " Select "
            sQuery &= " PODtl.pRowID As PODTL_RowID,PODtl.ItemID As PODTL_ItemID, "
            sQuery &= " MHdr.pRowID MRP_RowID,Isnull(MHdr.ItemQty,0) As MRP_ItemQty, "
            sQuery &= " MCS.pRowID As CS_RowID,Isnull(MCS.MaterialID,'') As CS_MatID,Isnull(Mat.ItemNo,'') As Mat_No,Isnull(Mat.ItemDescr,'') As Mat_Descr,Isnull(Mat.Numval1,0) As IsColor,Isnull(Mat.Numval1,0) As IsWidth, "
            sQuery &= " Isnull(MCS.ColorID,'') As Mat_ColorID,Isnull(MCS.MaterialWidth,'') As Mat_Width,Isnull(MCS.CUnitID,'') AS CUnitID,Isnull(MCS.TotalConsumptionQty,'') As CS_MatQty,Isnull(Mat.PurchUnitID,'') As AUnitID, "
            sQuery &= " '' As RW_RowID,0 As Mat_Type,0 As MatStatus,0 As MRPStatus "
            sQuery &= " from POMRPCostSheet MCS "
            sQuery &= " Inner Join POMRPHdr MHdr on MHdr.pRowID=MCS.POMRPHdrID  "
            sQuery &= " Left Join vwMaterialMst Mat on Mat.pRowID=MCS.MaterialID "
            sQuery &= " Inner Join POItemDtl PODtl on PODtl.pRowID=MHdr.PoItemDtlID "
            sQuery &= " Where MCS.ComponentType=1  And MHdr.recEnable=1 And MCS.recEnable=1 And MHdr.Status='70' aND MCS.Buy=0  "
            sQuery &= " And MHdr.PoItemDtlID In  (Select pRowID from POItemDtl Where POItemHdrID In (Select pRowID from POItemHdr Where POID='" & sPOHdrID & "')) "

            sQuery &= " Union All "

            sQuery &= " Select "
            sQuery &= " PODtl.pRowID As PODTL_RowID,PODtl.ItemID As PODTL_ItemID, "
            sQuery &= " MHdr.pRowID MRP_RowID,Isnull(MHdr.ItemQty,0) As MRP_ItemQty, "
            sQuery &= " MCS.pRowID As CS_RowID, "
            sQuery &= " Isnull(RW.RMaterialID,'') As CS_MatID,Isnull(RMat.ItemNo,'') As Mat_No,Isnull(RMat.ItemDescr,'') As Mat_Descr,Isnull(RMat.Numval1,0) As IsColor,Isnull(RMat.Numval2,0) As IsWidth, "
            sQuery &= " Isnull(RW.ColorID,'') As Mat_ColorID,Isnull(RW.Width,'') As Mat_Width,Isnull(RW.CUnitID,'') AS CUnitID,Isnull(RW.ReqTotalQty,0) As CS_MatQty,Isnull(RMat.PurchUnitID,'') As AUnitID, "
            sQuery &= " RW.pRowiD As RW_RowID,1 As Mat_Type,0 As MatStatus,0 As MRPStatus "
            sQuery &= " from POMRPRawMaterial RW "
            sQuery &= " Inner Join POMRPCostSheet MCS on MCS.pRowID=RW.POMRPCSID "
            sQuery &= " Inner Join POMRPHdr MHdr on MHdr.pRowID=MCS.POMRPHdrID  "
            sQuery &= " Left Join vwMaterialMst RMat on RMat.pRowID=RW.RMaterialID "
            sQuery &= " Inner Join POItemDtl PODtl on PODtl.pRowID=MHdr.PoItemDtlID "
            sQuery &= " Where RW.recEnable=1 And MCS.recEnable=1 And MCS.ComponentType=1  And MHdr.Status='70' aND MCS.Buy=1 "
            sQuery &= " And MHdr.PoItemDtlID In  (Select pRowID from POItemDtl Where POItemHdrID In (Select pRowID from POItemHdr Where POID='" & sPOHdrID & "')) "

         
            DataSet = CommonFxn.GetData(sQuery)
            dtItemMaterial = DataSet.Tables(0)
            If dtItemMaterial.Rows.Count < 1 Then Return False
            Return True
        End Function
#End Region

#Region "Validation"
        Protected Sub CheckMode()
            Dim iStatus, IsRelAndDe As Integer
            Dim dr() As DataRow
            IsRelAndDe = 0
            iStatus = Val(sAllocation_Status)
            If intMode > 0 Then
                dr = dtItemMaterial.Select("MatStatus=1")
                If iStatus = 70 And dr.Length > 0 Then IsRelAndDe = 1
            End If
            

            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") 'Add
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") 'View

            blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018") 'Hold

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") 'Approve
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") 'Delete
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") 'Close

            blnCancel = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") 'Cancel

            blnRelease = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031") And IsRelAndDe > 0 'Release
            blnDeallocate = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "035") And IsRelAndDe > 0 'Deallocate
            'blnHold = True
            'blnApprove = True
            'blnRelease = True And IsRelAndDe > 0
            'blnDeallocate = True And IsRelAndDe > 0


            If iStatus = 0 Then blnReady = blnEdit : blnRework = False : blnApprove = False : blnRelease = False : blnDeallocate = False : blnClose = False
            If iStatus = 18 Then blnRework = blnHold : blnHold = False : blnApprove = False : blnRelease = False : blnDeallocate = False : blnClose = False : blnEdit = False
            If iStatus = 20 Then blnRework = blnEdit : blnEdit = False : blnReady = False : blnRelease = False : blnDeallocate = False : blnClose = False

            If iStatus = 50 Then blnRework = False : blnApprove = False : blnEdit = False : blnReady = False : blnRelease = False : blnDeallocate = False : blnClose = False : blnDelete = False : blnCancel = False : blnHold = False
            If iStatus = 70 Then blnRework = blnApprove And IsRelAndDe > 0 : blnApprove = False : blnEdit = False : blnReady = False : blnHold = False : blnDelete = False
            If iStatus = 80 Then blnRework = False : blnApprove = False : blnEdit = False : blnReady = False : blnDeallocate = False : blnRelease = False : blnDelete = False : blnCancel = False : blnHold = False
            If iStatus = 85 Then blnRework = False : blnApprove = False : blnEdit = False : blnReady = False : blnDeallocate = False : blnRelease = False : blnDelete = False : blnCancel = False : blnHold = False
            If iStatus = 65 Then blnRework = False : blnApprove = False : blnEdit = False : blnReady = False : blnDeallocate = False : blnRelease = False : blnDelete = False : blnCancel = False : blnHold = False : blnClose = False
            btnAddNew.Visible = blnAdd : btnUpdate.Visible = blnEdit : btnReady.Visible = blnReady : btnRework.Visible = blnRework : btnHold.Visible = blnHold
            btnApprove.Visible = blnApprove : btnCancel.Visible = blnCancel : btnClose.Visible = blnClose : btnDelete.Visible = blnDelete
        End Sub
        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem
            mnuPOOptions.Items.Clear()
            If btnAddNew.Visible And intMode = 0 Then
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Save", "javascript:ClickServerSizeButton(" & Chr(34) & btnAddNew.ClientID & Chr(34) & ")", "..\..\sysImages\add.gif")
                mnuPOOptions.Items.Add(c1MenuItem)
            End If

            If intMode > 0 Then
                If btnUpdate.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnUpdate.ClientID & Chr(34) & ")", "..\..\sysImages\add.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If

                ' --- Ready VPO ------------------------------------btnReady
                If btnReady.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Ready", "javascript:ClickServerSizeButton(" & Chr(34) & btnReady.ClientID & Chr(34) & ")", "..\..\sysImages\ready_star.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If

                ' --- Hold VPO ------------------------------------btnHold
                If btnHold.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", FrontObject.CommonStatus(20))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Rework PO -----------------------------------
                If btnRework.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Approve PO Mat----------------------------------
                If btnApprove.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve & Lock", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(70, , True))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Release PO Mat----------------------------------
                If blnRelease Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Release All", "javascript:ReleaseAndDeallocate(2,0,'','')", FrontObject.CommonStatus(80, , True))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Deallocate PO Mat----------------------------------
                If blnDeallocate Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Deallocate All", "javascript:ReleaseAndDeallocate(3,0,'','')", FrontObject.CommonStatus(85, , True))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Cancel PO -----------------------------------btnCancel
                If btnCancel.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:CancelAllocation(" & Chr(34) & btnCancelSet.ClientID & Chr(34) & ")", FrontObject.CommonStatus(50))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------


                ' --- Close PO -----------------------------------
                If btnClose.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", FrontObject.CommonStatus(65))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Delete PO -----------------------------------
                If btnDelete.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

               


            End If

        End Sub
#End Region

#Region "Button Event"
        Private Sub SaveBtn_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAddNew.ServerClick
            Dim sPO_RowID, strAllocationdate, strAllocationNo As String
            sPO_RowID = Trim(Request("hdPOID")) : strAllocationNo = ""
            strAllocationdate = Trim(Request("txtAllocationDate"))
            sCompanyID = Trim(Request("hdCompanyID"))
            sStoreID = Trim(Request("hdAllocationPlaceID"))

            If sCompanyID = "" Then
                ErrorCode2Msg("Company Not Exists!!!")
                Exit Sub
            End If


            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If




            'Generate New Row Number
            strHdr_pRowID = CommonFxn.GenerateNewID("POMaterialAllocationHdr")

            sQuery = "Insert Into POMaterialAllocationHdr(pRowID,LocID,IIAllocationNo,AllocationSrNo,CommunityID,CompanyID,POHdrID,AllocationDate,StoreID,Status,Remark,recEnable,recDirty,recAddUser,recAddDt,recUser,recDt)"
            sQuery &= " Values ('" & strHdr_pRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strAllocationNo & "',0,'','" & sCompanyID & "','" & sPO_RowID & "'," & IIf(strAllocationdate <> "", CommonFxn.DateCheck.GetStr2DateToSave(strAllocationdate), " getdate() ") & ",'" & sStoreID & "','00' "
            sQuery &= ",'',1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',GetDate()"
            sQuery &= ")"

            If CommonFxn.ExecuteQuery(sQuery, strHdr_pRowID, "Insertion", "POMaterialAllocationHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Save Material Allocation Header!!")
                Exit Sub
            End If

            'Material List Insert
            If LoadPOItemCostSheet(sPO_RowID) Then
                If Not InsertMatDetailFromMRP(dtItemMaterial) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Insert Material Allocation detail!!")
                    Exit Sub
                End If
            End If
            'Material List Insert

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            blnRefresh = True
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", "POMatAfterHeader('" & strHdr_pRowID & "','" & strOptionID & "',1," & IIf(blnRefresh, 1, 0) & ");", True)
        End Sub

        Private Sub UpdateBtn_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim sAllocationNo As String
            Dim blnHdr, blnDtl As Boolean

            sAllocationNo = Trim(Request("txtAllocationNo"))
            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            blnHdr = GetHeaderData(sAllocationNo)
            blnDtl = GetMaterialData()

            If blnHdr Then
                If Not UpdateHeader() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Material Allocation Header!!")
                    Exit Sub
                End If
            End If

            If blnDtl Then
                If Not InsertUpdateMaterialDetail() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Update Material Allocation detail!!")
                    Exit Sub
                End If
            End If


            CommonFxn.ExecuteQuery("Commit Tran")
            blnRefresh = True
            ErrorCode2Msg("")
            LoadData()
        End Sub

        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancelSet.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick, btnReady.ServerClick, btnCancelSet.ServerClick
            Dim strErrMsg, strAllocationStatus As String
            Select Case UCase(sender.id)
                Case "BTNCANCELSET"
                    strAllocationStatus = "50"
                Case "BTNCLOSE"
                    strAllocationStatus = "65"
                Case "BTNHOLD"
                    strAllocationStatus = "18"
                Case "BTNAPPROVE"
                    strAllocationStatus = "70"
                Case "BTNREADY"
                    strAllocationStatus = "20"
                Case "BTNREWORK"
                    strAllocationStatus = "00"
                Case "BTNDELETE"
                    strAllocationStatus = "90"
                Case Else
                    strAllocationStatus = "00"
            End Select

            If Not UpdateMaterialAllocationStatus(strHdr_pRowID, strAllocationStatus, Trim(Request("hdCancelReason"))) Then
                Exit Sub
            End If



            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--BTNDELETE--", UCase(sender.id)) > 0, 1, 0)

            If intCloseMe = 0 Then LoadData()

            blnRefresh = True

        End Sub

        Private Sub Delete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            sQuery = "Delete From  POMaterialAllocationDtl  Where POMatAllocationHdrID='" & strHdr_pRowID & "'"
            If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Delete PO Material Allocation Details!!")
                Exit Sub
            End If


            sQuery = "Delete From  POMaterialAllocationhdr  Where pRowID='" & strHdr_pRowID & "'"
            If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Delete PO Material Allocation Header!!")
                Exit Sub
            End If


            CommonFxn.ExecuteQuery("Commit Tran")
            intCloseMe = 1 : blnRefresh = True
        End Sub

        Private Sub DeallocateAndRelease_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnReleaseAndDeallocate.ServerClick
            Dim iType, iValue As Integer
            Dim sString, sMRP_ID, sADTL_RowID, sArray(), strVal As String
            sString = Trim(hdReleaseAndDeallocate.Value)
            If sString = "" Then Exit Sub
            sArray = sString.Split("|")
            If sArray.Length < 1 Then Exit Sub
            iType = Val(sArray(0))
            iValue = Val(sArray(1))
            sMRP_ID = Trim(sArray(2))
            sADTL_RowID = Trim(sArray(3))

            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            strVal = IIf(iType = 2, ",MatReleaseDt=getdate()", ",MatDeallocateDt=getdate()")
            If iValue = 2 And sADTL_RowID <> "" Then 'Single Material Option

                sQuery = " Update POMaterialAllocationDtl Set MatStatus=" & iType & " " & strVal & " Where pRowID='" & sADTL_RowID & "' And POMatAllocationHdrID='" & strHdr_pRowID & "' "

                If CommonFxn.ExecuteQuery(sQuery, sADTL_RowID, "Updation", "POMaterialAllocationDtl") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If

            ElseIf iValue = 1 And sMRP_ID <> "" Then 'All MRP Material Option
                sQuery = " Update POMaterialAllocationDtl Set MatStatus=" & iType & " " & strVal & " Where POMRPID='" & sMRP_ID & "' And POMatAllocationHdrID='" & strHdr_pRowID & "' And Isnull(MatStatus,0)=1 "
                If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMaterialAllocationDtl") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Else 'All Allocation Option
                sQuery = " Update POMaterialAllocationDtl Set MatStatus=" & iType & ",MRPStatus=" & iType & " " & strVal & " Where POMatAllocationHdrID='" & strHdr_pRowID & "' And Isnull(MatStatus,0)=1 "
                If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMaterialAllocationDtl") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            End If

        
            If iValue = 2 Or iValue = 1 Then
                sQuery = "Select Isnull(Sum((Case When Isnull(MatStatus,0)=1 Then 1 Else 0 End)),0) As MAllocate,Isnull(Sum((Case When Isnull(MatStatus,0)=2 Then 1 Else 0 End)),0) As MRelease,Isnull(Sum((Case When Isnull(MatStatus,0)=3 Then 1 Else 0 End)),0) As MDeAllocate  from POMaterialAllocationdtl Where POMRPID='" & sADTL_RowID & "' And POMatAllocationHdrID='" & strHdr_pRowID & "' And Isnull(MatStatus,0)>0 "
                DataSet = CommonFxn.GetData(sQuery)
                If DataSet.Tables(0).Rows.Count > 0 Then


                    If Val(DataSet.Tables(0).Rows(0).Item("MAllocate")) < 1 Then

                        If Val(DataSet.Tables(0).Rows(0).Item("MRelease")) > 0 Then

                            sQuery = " Update POMaterialAllocationDtl Set MRPStatusStatus=2 Where POMRPID='" & sMRP_ID & "' And POMatAllocationHdrID='" & strHdr_pRowID & "' "
                            If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMaterialAllocationDtl") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                            End If


                            sQuery = " Update POMRPHdr Set MRPMatAllocationStatus=2 Where pRowID='" & sMRP_ID & "'  "
                            If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMRPHdr") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                            End If

                        ElseIf Val(DataSet.Tables(0).Rows(0).Item("MDeAllocate")) > 0 Then
                            sQuery = " Update POMaterialAllocationDtl Set MRPStatusStatus=3 Where POMRPID='" & sMRP_ID & "' And POMatAllocationHdrID='" & strHdr_pRowID & "' "
                            If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMaterialAllocationDtl") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                            End If


                            sQuery = " Update POMRPHdr Set MRPMatAllocationStatus=3 Where pRowID='" & sMRP_ID & "'  "
                            If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMRPHdr") < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                            End If

                        End If
                    End If


                   
                End If
            Else
                'All PO Allocation Status Change Start
                sQuery = " Update POMaterialAllocationHdr Set Status='" & IIf(iType = 2, "80", "85") & "' Where pRowID='" & strHdr_pRowID & "' "
                If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMaterialAllocationHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
                'All PO Allocation Status Change End

                'All PO MRP Allocation Status Change Start
                sQuery = " Update POMRPHdr Set MRPMatAllocationStatus=" & iType & " Where pRowID in  "
                sQuery &= " (Select POMRPID from POMaterialAllocationdtl Where POMatAllocationHdrID='" & strHdr_pRowID & "' And Isnull(MatStatus,0)>0) "
                If CommonFxn.ExecuteQuery(sQuery, "", "Updation", "POMRPHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
                'All PO MRP Allocation Status Change End

            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            hdReleaseAndDeallocate.Value = ""
            blnRefresh = True
            ErrorCode2Msg("")
            LoadData()
        End Sub

        Private Sub DeleteBtn_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If


            sQuery = " Delete From POMaterialAllocationDtl Where POMatAllocationHdrID='" & strHdr_pRowID & "' And RecEnable=1 "
            If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Material detail could not delete!!!")
            End If
            'Added Tracking on (CommonFxn.ExecuteQuery) DataAudit by Vivek Singh 22-Jan-2016
            sQuery = " Delete From POMaterialAllocationHdr Where pRowID='" & strHdr_pRowID & "' "
            If CommonFxn.ExecuteQuery(sQuery, strHdr_pRowID, "Delete", "POMaterialAllocationHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("PO Material Allocation detail could not delete!!!")
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            hdReleaseAndDeallocate.Value = ""
            blnRefresh = True
            intCloseMe = 1
        End Sub
#End Region

#Region "Insert Update Data"
        Private Function InsertMatDetailFromMRP(ByVal dt As DataTable) As Boolean
            sFinYearID = CommonFxn.GetFiscalYear().Item("FiscalYearID")
            Dim sNewPRowID As String
            For M = 0 To dt.Rows.Count - 1
                sNewPRowID = CommonFxn.GenerateNewID("POMaterialAllocationDtl")
                sQuery = "Insert Into POMaterialAllocationDtl (pRowID,LocID,CommunityID,POMatAllocationHdrID,FinYearID,POItemDtlID,POMRPID,POMRPCSID,POMRPRWID,ItemID,OrderQty,MaterialID,CUnitID,MatReqQty,  "
                sQuery &= "AUnitID,MatAllocateQty,ColorID,SizeID,MatAddType,MatStatus,MRPStatus,recEnable,recDirty,recAddUser,recAddDt,recUser,recDt"
                sQuery &= ")"
                sQuery &= " Values ("
                sQuery &= "'" & sNewPRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','','" & strHdr_pRowID & "','" & sFinYearID & "',"
                sQuery &= "'" & Trim(dt.Rows(M).Item("PODTL_RowID")) & "','" & Trim(dt.Rows(M).Item("MRP_RowID")) & "','" & Trim(dt.Rows(M).Item("CS_RowID")) & "','" & Trim(dt.Rows(M).Item("RW_RowID")) & "','" & Trim(dt.Rows(M).Item("PODTL_ItemID")) & "',"
                sQuery &= "" & Val(dt.Rows(M).Item("MRP_ItemQty")) & ",'" & Trim(dt.Rows(M).Item("CS_MatID")) & "','" & Trim(dt.Rows(M).Item("CUnitID")) & "'," & Val(dt.Rows(M).Item("CS_MatQty")) & ","
                sQuery &= "'" & Trim(dt.Rows(M).Item("AUnitID")) & "',0,'" & Trim(dt.Rows(M).Item("Mat_ColorID")) & "','" & Trim(dt.Rows(M).Item("Mat_Width")) & "'," & Val(dt.Rows(M).Item("Mat_Type")) & "," & Val(dt.Rows(M).Item("MatStatus")) & "," & Val(dt.Rows(M).Item("MRPStatus")) & ","
                sQuery &= "1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',Getdate() )"

                If CommonFxn.ExecuteQuery(sQuery, sNewPRowID, "Insertion", "POMaterialAllocationDtl") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return False
                End If
            Next
            Return True

        End Function

        Private Function UpdateHeader() As Boolean
            Dim iError As Integer
            sQuery = " Update POMaterialAllocationHdr Set "
            sQuery &= " IIAllocationNo='" & dtHdr.Rows(0).Item("IIAllocationNo") & "', "
            sQuery &= " StoreID='" & dtHdr.Rows(0).Item("StoreID") & "', "
            sQuery &= " AllocationDate=" & CommonFxn.DateCheck.GetStr2DateToSave(dtHdr.Rows(0).Item("AllocationDate")) & ", "
            sQuery &= " recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                     " Where pRowID = '" & strHdr_pRowID & "' "

            iError = CommonFxn.ExecuteQuery(sQuery, strHdr_pRowID, "Updation", "POMaterialAllocationHdr")
            If iError < 0 Then
                ErrorCode2Msg("Could not Update VPO Header!")
                sQuery = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & sQuery & "|"
                Return False
            End If

            Return True
        End Function

        Private Function InsertUpdateMaterialDetail() As Boolean
            Dim IsSelected, iError, iMatAddType As Integer
            Dim spRowID, sNewPRowID As String
            sFinYearID = CommonFxn.GetFiscalYear().Item("FiscalYearID")
            For M = 0 To dtItemMaterial.Rows.Count - 1
                spRowID = Trim(dtItemMaterial.Rows(M).Item("RowID"))
                IsSelected = Val(dtItemMaterial.Rows(M).Item("IsSelected"))
                iMatAddType = Val(dtItemMaterial.Rows(M).Item("MatAddType"))
                If spRowID = "" And IsSelected > 0 Then
                    sNewPRowID = CommonFxn.GenerateNewID("POMaterialAllocationDtl")
                    sQuery = "Insert Into POMaterialAllocationDtl(pRowID,LocID,CommunityID,POMatAllocationHdrID,FinYearID,POMRPID,POMRPCSID,POMRPRWID,POItemDtlID,ItemID,OrderQty,MaterialID,ColorID,SizeID,MatReqQty,CUnitID,MatAllocateQty,AUnitID,MatStatus,MRPStatus,recEnable,recDirty,recAddUser,recAddDt,recUser,recDt,MatAddType,MatRate)"
                    sQuery &= " Values ("
                    sQuery &= "'" & sNewPRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','','" & strHdr_pRowID & "','" & sFinYearID & "',"
                    sQuery &= "'" & Trim(dtItemMaterial.Rows(M).Item("MRP_RowID")) & "'," & IIf(iMatAddType = 2, "NULL", "'" & Trim(dtItemMaterial.Rows(M).Item("MRP_CSRowID")) & "'") & "," & IIf(iMatAddType = 2, "NULL", "'" & Trim(dtItemMaterial.Rows(M).Item("POMRPRWID")) & "'") & ",'" & Trim(dtItemMaterial.Rows(M).Item("D_RowID")) & "','" & Trim(dtItemMaterial.Rows(M).Item("D_ItemID")) & "',"
                    sQuery &= "" & Val(dtItemMaterial.Rows(M).Item("D_OrderQty")) & ",'" & Trim(dtItemMaterial.Rows(M).Item("MaterialID")) & "','" & Trim(dtItemMaterial.Rows(M).Item("Mat_ColorID")) & "','" & Trim(dtItemMaterial.Rows(M).Item("Mat_Width")) & "'," & Val(dtItemMaterial.Rows(M).Item("MatReqQty")) & ",'" & Trim(dtItemMaterial.Rows(M).Item("Mat_ReqQtyCUnitID")) & "'," & Val(dtItemMaterial.Rows(M).Item("MatAllocateQty")) & ",'" & Trim(dtItemMaterial.Rows(M).Item("Mat_AUnitID")) & "'," & Val(dtItemMaterial.Rows(M).Item("MatStatus")) & "," & Val(dtItemMaterial.Rows(M).Item("MRPStatus")) & ","
                    sQuery &= "1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',Getdate()," & iMatAddType & ","
                    sQuery &= "" & Val(dtItemMaterial.Rows(M).Item("MatRate"))
                    sQuery &= ")"
                    If CommonFxn.ExecuteQuery(sQuery, sNewPRowID, "Insertion", "POMaterialAllocationDtl") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Return False
                    End If
                Else
                    If IsSelected = 1 Then
                        sQuery = "Update POMaterialAllocationDtl Set "
                        sQuery &= "MatReqQty=" & Val(dtItemMaterial.Rows(M).Item("MatReqQty")) & ","
                        sQuery &= "ColorID='" & Trim(dtItemMaterial.Rows(M).Item("Mat_ColorID")) & "',"
                        sQuery &= "SizeID='" & Trim(dtItemMaterial.Rows(M).Item("Mat_Width")) & "',"
                        sQuery &= "MatAllocateQty=" & Val(dtItemMaterial.Rows(M).Item("MatAllocateQty")) & ","
                        sQuery &= "MatStatus=" & Val(dtItemMaterial.Rows(M).Item("MatStatus")) & ","
                        sQuery &= "MRPStatus=" & Val(dtItemMaterial.Rows(M).Item("MRPStatus")) & ", "
                        sQuery &= "MatRate = " & Val(dtItemMaterial.Rows(M).Item("MatRate")) & ", "
                        sQuery &= "recUser='" & CommonFxn.User.ID & "',"
                        sQuery &= "recDt=Getdate()"
                        sQuery &= " Where pRowID='" & spRowID & "'"
                        iError = CommonFxn.ExecuteQuery(sQuery, spRowID, "Updation", "POMaterialAllocationDtl")
                        If iError < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            sQuery = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & sQuery & "|"
                            Return False
                        End If
                    Else
                        sQuery = "Delete From  POMaterialAllocationDtl  Where pRowID='" & spRowID & "'"
                        If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                            CommonFxn.ExecuteQuery("Rollback Tran")
                            Return False
                        End If
                    End If

                End If
            Next

            Return True
        End Function

        Public Function UpdateMaterialAllocationStatus(ByVal strVPOID As String, ByVal strStatus As String, ByVal strCancelReason As String) As Boolean
            Dim arrCancelReason() As String
            POFxn = New POClass(CommonFxn)

            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If

            sQuery = " Update POMaterialAllocationHdr Set Status = '" & strStatus & "', "

            'If PO Cancel Then Excute
            If Val(strStatus) = 50 Then
                arrCancelReason = strCancelReason.Split("|")
                sQuery &= " CancelID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
                    " CancelReason = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', "
            End If
            'If PO Cancel Then Excute

            sQuery &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strVPOID & "' "
            If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Cannot Update Status!")
                Return False
            End If
            If Val(strStatus) = 70 Then
                sQuery = " Update POMaterialAllocationDtl Set MRPStatus=1,MatStatus=(Case When MatAllocateQty>0 Then 1 Else 0 End),MatAllocateDt=getDate(), "
                sQuery &= "  recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' "
                sQuery &= "  Where POMatAllocationHdrID = '" & strVPOID & "' "
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Update Material Status!")
                    Return False
                End If
                sQuery = " Update POMRPHdr Set MRPMatAllocationStatus=1  "
                sQuery &= "  Where pRowID in (Select POMRPID from POMaterialAllocationDtl Where  POMatAllocationHdrID = '" & strVPOID & "' ) "
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Update MRP Allocation Status!")
                    Return False
                End If
            ElseIf Val(strStatus) = 0 And Val(sAllocation_Status) = 70 Then
                sQuery = " Update POMaterialAllocationDtl Set MRPStatus=0,MatStatus=0, "
                sQuery &= "  recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' "
                sQuery &= "  Where POMatAllocationHdrID = '" & strVPOID & "' "
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Update Material Status!")
                    Return False
                End If
                sQuery = " Update POMRPHdr Set MRPMatAllocationStatus=0 "
                sQuery &= "  Where pRowID in (Select POMRPID from POMaterialAllocationDtl Where  POMatAllocationHdrID = '" & strVPOID & "' ) "
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Update MRP Allocation Status!")
                    Return False
                End If
            End If
            CommonFxn.ExecuteQuery("Commit Tran")

            'Insert Log
            If Val(strStatus) = 20 Or Val(strStatus) = 50 Or Val(strStatus) = 65 Then
                POFxn.InsertModLog(IIf(Val(strStatus) = 50, "027", IIf(Val(strStatus) = 20, "029", "028")), strVPOID, "POMaterialAllocationHdr", "PO Material Allocation Status changed to " & IIf(Val(strStatus) = 50, "Cancelled", IIf(Val(strStatus) = 20, "On Hold", "Closed")))
            End If
            'Insert Log

            Return True
        End Function
#End Region

#Region "GetData"
        Private Function GetHeaderData(ByVal sAllocationNo As String) As Boolean
            Dim blnDirty As Boolean
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IIAllocationNo", Trim(sAllocationNo), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AllocationDate", Request("txtAllocationDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "StoreID", Request("hdAllocationPlaceID"), blnDirty)
            Return blnDirty
        End Function

        Private Function GetMaterialData() As Boolean
            Dim MatTypeID, MatTypeName, sMatSave, sMainArray(), sSubArray() As String
            Dim dr(), Ndr As DataRow
            For Type = 0 To dtMaterialType.Rows.Count - 1
                MatTypeID = Trim(dtMaterialType.Rows(Type)("MainID"))
                MatTypeName = Trim(dtMaterialType.Rows(Type)("MainDescr"))
                sMatSave = Trim(Request("hdMatTypeSave_" & MatTypeID))

                If sMatSave = "" Then Continue For
                sMainArray = sMatSave.Split("|")
                If sMainArray.Length < 1 Then Continue For

                'Array Loop Start
                For MLoop = 0 To sMainArray.Length - 1
                    If sMainArray(MLoop) = "" Then Continue For
                    sSubArray = sMainArray(MLoop).Split("~")

                    If sSubArray.Length > 8 Then

                        dr = dtItemMaterial.Select("RowID='" & sSubArray(0) & "'")

                        If dr.Length < 1 Then
                            Ndr = dtItemMaterial.NewRow()
                            Ndr("RowID") = ""
                            Ndr("MRP_RowID") = Trim(sSubArray(1))
                            Ndr("MRP_CSRowID") = Trim(sSubArray(2))

                            Ndr("D_RowID") = Trim(sSubArray(3))
                            Ndr("D_ItemID") = Trim(sSubArray(4))
                            Ndr("D_OrderQty") = Val(sSubArray(5))
                            Ndr("MaterialID") = Trim(sSubArray(6))
                            Ndr("Mat_ColorID") = Trim(sSubArray(7))
                            Ndr("Mat_Width") = Trim(sSubArray(8))

                            Ndr("MatReqQty") = Val(sSubArray(9))
                            Ndr("Mat_ReqQtyCUnitID") = Trim(sSubArray(10))

                            Ndr("MatAllocateQty") = Val(sSubArray(11))
                            Ndr("Mat_AUnitID") = Trim(sSubArray(12))

                            Ndr("MatAddType") = Val(sSubArray(13))

                            Ndr("POMRPRWID") = Trim(sSubArray(14))
                            Ndr("MatStatus") = Val(sSubArray(15))
                            Ndr("MRPStatus") = Val(sSubArray(16))

                            Ndr("IsSelected") = Val(sSubArray(17))
                            Ndr("MatRate") = Val(sSubArray(18))

                            dtItemMaterial.Rows.Add(Ndr)
                        Else
                            dr(0).Item("MatReqQty") = Val(sSubArray(9))
                            dr(0).Item("Mat_ReqQtyCUnitID") = Trim(sSubArray(10))
                            dr(0).Item("MatAllocateQty") = Val(sSubArray(11))
                            dr(0).Item("Mat_ColorID") = Trim(sSubArray(7))
                            dr(0).Item("Mat_Width") = Trim(sSubArray(8))
                            dr(0).Item("Mat_AUnitID") = Val(sSubArray(12))

                            dr(0).Item("IsSelected") = Val(sSubArray(17))
                            dr(0).Item("MatRate") = Val(sSubArray(18))
                        End If


                    End If

                Next
                'Array Loop End

            Next
            Return True
        End Function
#End Region

#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region "HTML Data"
        Public Sub DisplayHTML()

            If intMode < 1 Then Exit Sub
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "MaterialDetail")
            Response.Write("<table id='Material_Tbl' name='Material_Tbl' width='100%' cellspacing='0' cellpadding='0' border='0' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
           " onclick='ShowTree(" & Chr(34) & "MaterialDetail" & Chr(34) & ", true)' " & _
           " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                   & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
           " name='exImgMaterialDetail' id='exImgMaterialDetail' />")
            Response.Write("&nbsp;<a id='aMaterialDetail' name='aMaterialDetail' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "MaterialDetail" & Chr(34) & ", true)'>")
            Response.Write("Material Detail</a>")
            Response.Write("</td>")

           
            Response.Write("<td colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            If Val(sAllocation_Status) = 0 Then Response.Write("<a class='AncHomePage XXSmall Bold' onclick=javascript:DynamicHelp(1) >&nbsp;Add Material From MRP&nbsp;(" & dr_PendingMRP.Length & ")</a>&nbsp;&nbsp;")

            If Val(sAllocation_Status) = 70 Then
                If blnRelease Then Response.Write("<a class='AncHomePage XXSmall Bold' onclick=javascript:DynamicHelp(2) title='Release Material'>&nbsp;Release MRP Material&nbsp;(" & Val(dr_AllocatedMat.Length) & ")</a>&nbsp;|&nbsp;")
                If blnDeallocate Then Response.Write("<a class='AncHomePage XXSmall Bold' onclick=javascript:DynamicHelp(3) title='Deallocate Material'>&nbsp;Deallocate MRP Material&nbsp;(" & Val(dr_AllocatedMat.Length) & ")</a>&nbsp;&nbsp;")
            End If



            Response.Write("</td>")
            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")

            For Type = 0 To dtMaterialType.Rows.Count - 1
                Dim MatTypeID, MatTypeName As String
                MatTypeID = Trim(dtMaterialType.Rows(Type)("MainID"))
                MatTypeName = Trim(dtMaterialType.Rows(Type)("MainDescr"))
                Response.Write("<tr id='exMaterialDetail' name='exMaterialDetail' " _
                          & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td colspan='6' width='100%' align='center' valign='top' class='BorderBottomSilver BorderRightSilver' >")

                Response.Write("<table Id='MaterialType_" & Type & "' name='MaterialType_" & Type & "' width='95%'>")
                DisplayMaterialType(MatTypeID, MatTypeName, "MaterialType_" & Type & "")
                Response.Write("</table>")


                Response.Write("<br></td>")
                Response.Write("</tr>")
            Next



            Response.Write("<tr><td colspan='6' width='100%' class='BorderTopSilver'></td></tr>")
            Response.Write("</table>")
        End Sub

        Protected Sub DisplayMaterialType(ByVal sMatType As String, ByVal sMatName As String, ByVal sFormConfig As String)
            Dim intCSShowNoShow As FrontCommon.FormContentShow
            intCSShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sFormConfig)
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' colspan = '4'>")
            Response.Write("<img style='cursor: pointer' " & _
                    " onclick='javascript:ShowCSTree(" & Chr(34) & sFormConfig & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImg" & sFormConfig & "' id='exImg" & sFormConfig & "' />&nbsp;")
            Response.Write("</td>")

            Response.Write("<td colspan='2' class=''>")
            Response.Write("<a id='ancCaption" & sMatType & "' class='questions' " _
             & " style='Font-Weight:" & IIf(intCSShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";' " _
             & " href='javascript:ShowCSTree(" & Chr(34) & sFormConfig & Chr(34) & ", true)'>")
            Response.Write("" & sMatName & "<span id='MatCount_" & sMatType & "' name='MatCount_" & sMatType & "'></span></a>")
            Response.Write("</td>")

            Response.Write("<td nowrap width='1%' align='right' colspan = '2' valign='middle' class=''>")

            Response.Write("<input type='hidden' name='hdMatTypeID_" & sMatType & "' id='hdMatTypeID_" & sMatType & "' />")
            Response.Write("<input type='hidden' name='hdMatTypeSave_" & sMatType & "' id='hdMatTypeSave_" & sMatType & "' />")

            Response.Write("<input type='text' name='txtMatTypeDS_" & sMatType & "' id='txtMatTypeDS_" & sMatType & "' " _
                               & " onfocus='MatType_HelpSelected(" & Chr(34) & sMatType & Chr(34) & ")' style='width:0px;height:0px;' />")

            Response.Write("<img title='Add New' style='cursor: pointer' onclick=javascript:OpenMaterialHelp('hdMatTypeID_" & sMatType & "','txtMatTypeDS_" & sMatType & "','" & sMatType & "') " _
                   & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                   & " alt='Select " & Replace(sMatName, "'", "&#39;") & "' name='imgHelp' />&nbsp;")

            Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "MATERIALNAV" & Chr(34) & ", " & Chr(34) & sMatType & Chr(34) & ")' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                & " alt='Configure " & Replace(sMatName, "'", "&#39;") & "' name='imgHelp' />")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='ex" + sFormConfig + "' name='ex" + sFormConfig + "' " _
               & " style='display: " & IIf(intCSShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td nowrap colspan = '8' align='left' valign='top'>")

            Response.Write("<table id='Tbl_" & sMatType & "' name='Tbl_" & sMatType & "' " _
              & " cellspacing='0' cellpadding='0' width='100%' border='0' ></table>")

            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub

        Public Sub DisplayItemList()
            If IsNothing(dtItemDtl) Then Exit Sub
            Dim strValue As String
            Response.Write("<input type='hidden' id='hdRowNo' name='hdRowNo'  value=''/>")
            Response.Write("<input type='hidden' id='hdMatType' name='hdMatType'  value=''/>")
            Response.Write("<table id='Item_Tbl' name='Item_Tbl' width='100%' cellspacing='0' cellpadding='0' border='0'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td align='center' class='BorderLeftSilver BorderTopSilver Bold'>S.No.</td>")
            Response.Write("<td align='center' class='BorderLeftSilver BorderTopSilver Bold'>Item Set Code</td>")
            Response.Write("<td align='center' class='BorderLeftSilver BorderTopSilver Bold'>Item No</td>")
            Response.Write("<td align='center' class='BorderLeftSilver BorderTopSilver Bold'>Order Qty</td>")
            Response.Write("</tr>")

            For I = 0 To dtItemDtl.Rows.Count - 1
                strValue = "javascript:ItemSelected(" & Chr(34) & I & Chr(34) & ")"
                Response.Write("<tr height='22'>")
                Response.Write("<td align='center' class='BorderLeftSilver BorderTopSilver'>" & (I + 1) & ".")
                Response.Write("<input type='hidden' id='HdPoItemHdrID_" & I & "' name='HdPoItemHdrID_" & I & "'  value='" & Trim(dtItemDtl.Rows(I).Item("H_RowID")) & "'/>")
                Response.Write("<input type='hidden' id='HdPoItemDtlID_" & I & "' name='HdPoItemDtlID_" & I & "'  value='" & Trim(dtItemDtl.Rows(I).Item("D_RowID")) & "'/>")
                Response.Write("<input type='hidden' id='HdItemID_" & I & "' name='HdItemID_" & I & "'  value='" & Trim(dtItemDtl.Rows(I).Item("D_ItemID")) & "'/>")
                Response.Write("<input type='hidden' id='HdPoItemSet_" & I & "' name='HdPoItemSet_" & I & "'  value='" & FrontObject.FixJSText(dtItemDtl.Rows(I).Item("H_ItemSet")) & "'/>")
                Response.Write("<input type='hidden' id='HdPoItemNo_" & I & "' name='HdPoItemNo_" & I & "'  value='" & Trim(dtItemDtl.Rows(I).Item("I_ItemNo")) & "'/>")
                Response.Write("<input type='hidden' id='HdPoItemQty_" & I & "' name='HdPoItemQty_" & I & "'  value='" & Val(dtItemDtl.Rows(I).Item("D_OrderQty")) & "'/>")

                Response.Write("</td>")
                Response.Write("<td align='left' class='BorderLeftSilver BorderTopSilver'><a class='questions SmallCaps' style='cursor:pointer;' onclick=" & strValue & " >" & Trim(dtItemDtl.Rows(I).Item("H_ItemSet")) & "</a></td>")
                Response.Write("<td align='center' class='BorderLeftSilver BorderTopSilver'><a class='questions SmallCaps' style='cursor:pointer;' onclick=" & strValue & " >" & Trim(dtItemDtl.Rows(I).Item("I_ItemNo")) & "</a></td>")
                Response.Write("<td align='center' class='BorderLeftSilver BorderTopSilver'><a class='questions SmallCaps' style='cursor:pointer;' onclick=" & strValue & " >" & Val(dtItemDtl.Rows(I).Item("D_OrderQty")) & "</a></td>")
                Response.Write("</tr>")
            Next

            Response.Write("</table>")
        End Sub
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region "Ajax Method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetPODetail(ByVal strPOID As String) As String
            Dim str As String
            str = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            sQuery = "Select POHdr.POType,Isnull(POHdr.IIPONo,'') as IIPONo,POHdr.pRowID,dbo.CDate(ISNULL(POHdr.BuyerPODt, POHdr.ReciptDate)) AS BuyerPO_Date, dbo.CDate(POHdr.ReciptDate) As Recipt_Date, "
            sQuery &= "Isnull(Co.DisplayName,'') As CompanyName,Isnull(CompanyID,'') As CompanyID,POHdr.Status As POStatus, "
            sQuery &= "Isnull(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo,"
            sQuery &= "ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(c.DisplayName,'') As Customer, ISNULL(Dept.MainDescr,'') as Department,"
            sQuery &= "ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As Vendor,"
            sQuery &= "ISNULL(Team.TeamDescr,'') as Team, ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR,"
            sQuery &= "ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR,"
            sQuery &= ""

            If CommonFxn.User.ContactType > 0 Then          ' Customer / Vendor
                sQuery &= " 1 As TeamMode "
            Else
                sQuery &= " ISNULL((Select Count(*) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' Or UserTeams.SubTeamID = POHdr.LRID) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),0) As TeamMode "
            End If

            sQuery &= " from POHdr "
            sQuery &= " INNER JOIN AssoHeader c on c.pRowID = POHdr.CustomerID "
            sQuery &= " INNER JOIN AssoHeader v on v.pRowID = POHdr.VendorID "
            sQuery &= " Left JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID "
            sQuery &= " LEFT JOIN AssoDepartment BuyDept On BuyDept.AssoMainID = c.AssociateTypeID And BuyDept.AssoID = c.pRowID And BuyDept.pRowID = POHdr.DeptID "
            sQuery &= " LEFT JOIN GenMst Dept On Dept.pGenRowID = BuyDept.DeptID "
            sQuery &= " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID "
            sQuery &= " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam "
            sQuery &= " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID "
            sQuery &= ""
            sQuery &= ""
            sQuery &= " Where POHdr.pRowID='" & strPOID & "' And POHdr.recEnable=1 "
            DataSet = CommonFxn.GetData(sQuery)
            If DataSet.Tables(0).Rows.Count < 1 Then Return ""

            str = DataSet.Tables(0).Rows(0).Item("pRowID") '0 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("IIPONo")) '1 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("Recipt_Date")) '2 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("BuyerPONo")) '3 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("BuyerPO_Date")) '4 Index Row_ID

            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("CompanyName")) '5 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("CompanyID")) '6 Index Row_ID

            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("Vendor")) '7 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("VendorID")) '8 Index Row_ID

            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("Customer")) '9 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("CustomerID")) '10 Index Row_ID

            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("Vendor")) '11 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("VendorID")) '12 Index Row_ID


            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("MR")) '13 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("MRTeam")) '14 Index Row_ID


            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("LR")) '15 Index Row_ID
            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("LRID")) '16 Index Row_ID

            str &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("Team")) '17 Index Row_ID

            Return str
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMaterialString(ByVal sMaterialID As String) As String
            Dim strMatStr, strQry As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            ' == Build Query ============================================================================================
            strQry = " Select " & _
                " mat.pRowID As MaterialID,Isnull(mat.ItemTypeID,'') As ItemTypeID,Isnull(mat.ItemNo,'') As ItemNo,Isnull(mat.ItemDescr,'') As ItemDescr,ISNULL(mat.CategoryID,'') As CategoryID, ISNULL(mat.CategoryDs,'') as CategoryDs, " & _
                " Isnull(mat.PurchUnitID,'') As CUnitID,ISNULL(CUnit.MainDescr,'') As CUnitName,Isnull(mat.PurchUnitID2,'') As PUnitID,ISNULL(PUnit.MainDescr,'') As PUnitName, " & _
                " mat.Numval1,mat.Numval2,mat.Numval3,mat.Numval4, " & _
                " 120 As InHandStock " & _
                " From vwMaterialMst mat " & _
                " LEFT JOIN GenMst CUnit On CUnit.pGenRowID = mat.PurchUnitID " & _
                " LEFT JOIN GenMst PUnit On PUnit.pGenRowID = mat.PurchUnitID2 " & _
                " Where mat.pRowID = '" & Trim(sMaterialID) & "' "
            ' ------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If DataSet.Tables(0).Rows.Count < 1 Then Return ""
            strMatStr = ""
            strMatStr &= Trim(DataSet.Tables(0).Rows(0).Item("MaterialID"))        ' MaterialID -0
            strMatStr &= "|" & Val(DataSet.Tables(0).Rows(0).Item("InHandStock")) ' InHandStock -1
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("ItemNo"))      ' ItemNo -2
            strMatStr &= "|" & FrontObject.FixJSText(Trim(DataSet.Tables(0).Rows(0).Item("ItemDescr")))   ' ItemDescr -3
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("ItemTypeID"))      ' ItemTypeID -4
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("CategoryID"))  ' CategoryID -5
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("CategoryDs"))  ' CategoryDs -6
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("CUnitID"))     ' CUnitID -7
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("CUnitName"))   ' CUnitName -8
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("PUnitID"))     ' PUnitID -9
            strMatStr &= "|" & Trim(DataSet.Tables(0).Rows(0).Item("PUnitName"))   ' PUnitName -10
            strMatStr &= "|" & Val(DataSet.Tables(0).Rows(0).Item("Numval1"))     ' Numval1 -11
            strMatStr &= "|" & Val(DataSet.Tables(0).Rows(0).Item("Numval2"))     ' Numval2 -12
            strMatStr &= "|" & Val(DataSet.Tables(0).Rows(0).Item("Numval3"))     ' Numval3 -13
            strMatStr &= "|" & Val(DataSet.Tables(0).Rows(0).Item("Numval4"))     ' Numval4 -14
            Return strMatStr

        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMRPDetail(ByVal strMRPID As String, ByVal sPOHdrID As String) As String
            Dim str As String
            str = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            sQuery = " Select "
            sQuery &= " PODtl.pRowID As PODTL_RowID,PODtl.ItemID As PODTL_ItemID, "
            sQuery &= " MHdr.pRowID MRP_RowID,Isnull(MHdr.ItemQty,0) As MRP_ItemQty, "
            sQuery &= " MCS.pRowID As CS_RowID,Isnull(MCS.MaterialID,'') As CS_MaterialID,Isnull(MCS.RMaterialID,'') As CS_RMaterialID,MCS.Buy As CS_Buy,Isnull(MCS.TotalConsumptionQty,0) As CS_MatQty,Isnull(MCS.TotalRMaterialQty,0) As CS_RMatQty, "
            sQuery &= " Isnull(Mat.ItemNo,'') As Mat_No,Isnull(Mat.ItemDescr,'') As Mat_Descr,Isnull(RMat.ItemNo,'') As RMat_No,Isnull(RMat.ItemDescr,'') As RMat_Descr,Isnull(MCS.ColorID,'') As ColorID "
            sQuery &= " ,Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As I_ItemNo,Isnull(LTRIM(RTRIM(Itm.ItemDescr)),'') As I_ItemDescr, "
            sQuery &= " Isnull(Mat.ItemTypeID,'') As Mat_TypeID,Isnull(RMat.ItemTypeID,'') As RMat_TypeID "
            sQuery &= " from POMRPCostSheet MCS "
            sQuery &= " Inner Join POMRPHdr MHdr on MHdr.pRowID=MCS.POMRPHdrID "
            sQuery &= " Left Join vwMaterialMst Mat on Mat.pRowID=MCS.MaterialID "
            sQuery &= " Left Join vwMaterialMst RMat on RMat.pRowID=MCS.RMaterialID "
            sQuery &= " Inner Join POItemDtl PODtl on PODtl.pRowID=MHdr.PoItemDtlID "
            sQuery &= " Left Join ItemMst Itm On Itm.pRowID = PODtl.ItemID "

            sQuery &= " Where MCS.ComponentType=1  And MHdr.recEnable=1 And MCS.recEnable=1 And MHdr.Status='70' "
            sQuery &= " And MHdr.pRowID='" & strMRPID & "' "
            'sQuery &= " And MHdr.PoItemDtlID In  (Select pRowID from POItemDtl Where POItemHdrID In (Select pRowID from POItemHdr Where POID='" & sPOHdrID & "')) "

            DataSet = CommonFxn.GetData(sQuery)
            If DataSet.Tables(0).Rows.Count < 1 Then Return str

            For R = 0 To DataSet.Tables(0).Rows.Count - 1
                If str <> "" Then str &= "|"
                str &= Trim(DataSet.Tables(0).Rows(R).Item("PODTL_RowID"))        'PODtlID -0
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("MRP_RowID")) ' MRP No -1
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("CS_RowID")) ' MRP CS ID -2
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("PODTL_ItemID")) ' PO ItemID -3
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("I_ItemNo")) ' PO Item No -4
                str &= "~" & FrontObject.FixJSText(Trim(DataSet.Tables(0).Rows(R).Item("I_ItemDescr"))) ' PO Item Descr -5
                str &= "~" & Val(DataSet.Tables(0).Rows(R).Item("MRP_ItemQty")) ' Item Qty -6

                str &= "~" & Val(DataSet.Tables(0).Rows(R).Item("CS_Buy")) ' Buy -7
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("ColorID")) ' InHandStock -8

                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("Mat_TypeID")) ' InHandStock -9
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("CS_MaterialID")) ' InHandStock -10
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("Mat_No")) ' InHandStock -11
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("Mat_Descr")) ' InHandStock -12
                str &= "~" & Val(DataSet.Tables(0).Rows(R).Item("CS_MatQty")) ' InHandStock -13

                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("RMat_TypeID")) ' InHandStock -14
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("CS_RMaterialID")) ' InHandStock -15
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("RMat_No")) ' InHandStock -16
                str &= "~" & Trim(DataSet.Tables(0).Rows(R).Item("RMat_Descr")) ' InHandStock -17
                str &= "~" & Val(DataSet.Tables(0).Rows(R).Item("CS_RMatQty")) ' InHandStock -18

            Next

         

            Return str
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetUnitConversion(ByVal sUnit1 As String, ByVal sUnit12 As String) As String
            Dim strQry, strValue As String
            Dim dsUnit As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            strValue = ""

            If Trim(sUnit1) = "" And Trim(sUnit12) = "" Then Return ""

            strQry = "Select numval1 from GenDetailUnitConversion Where UnitID1='" & sUnit1 & "' And UnitID2='" & sUnit12 & "' "
            strQry &= "          " & Chr(253) & "            "
            strQry &= "Select numval1 from GenDetailUnitConversion Where UnitID1='" & sUnit12 & "' And UnitID2='" & sUnit1 & "' "

            dsUnit = CommonFxn.GetData(strQry)


            If dsUnit.Tables(0).Rows.Count > 0 Then
                strValue = "F"
                strValue &= "|" & Val(dsUnit.Tables(0).Rows(0).Item("numval1"))
                Return strValue
            End If

            If dsUnit.Tables(1).Rows.Count > 0 Then
                strValue = "L"
                strValue &= "|" & Val(dsUnit.Tables(1).Rows(0).Item("numval1"))
                Return strValue
            End If






            Return strValue
        End Function
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_MatType(ByVal sMatTypeID As String, ByVal sMatTypeName As String) As String
            Dim sScript_CS As String
            Dim dr() As DataRow
            sScript_CS = "// -------- " & sMatTypeID & " --------------------------------" & vbNewLine
            sScript_CS &= "MatType_setVars('" & sMatTypeID & "')" & vbNewLine
            If IsNothing(dtItemMaterial) Then Return sScript_CS
            dr = dtItemMaterial.Select("Mat_TypeID='" & sMatTypeID & "'")
            If dr.Length > 0 Then

                For D = 0 To dr.Length - 1
                    sScript_CS &= "MatType_AddItem('" & sMatTypeID & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("RowID")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("MRP_CSRowID")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("POMRPRWID")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("D_RowID")) & "',"
                    sScript_CS &= "'" & IIf(Val(dr(D).Item("MatAddType")) > 0, Trim(dr(D).Item("NEW_MRPID")), Trim(dr(D).Item("MRP_RowID"))) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("D_ItemID")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("I_ItemNo")) & "',"
                    sScript_CS &= "'" & FrontObject.FixJSText(Trim(dr(D).Item("I_ItemDescr"))) & "',"
                    sScript_CS &= "" & Val(dr(D).Item("D_OrderQty")) & ","
                    sScript_CS &= "'" & Trim(dr(D).Item("MaterialID")) & "',"
                    'Mat_CatID
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_CatID")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_No")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_Descr")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_TypeID")) & "',"
                    sScript_CS &= "" & Val(dr(D).Item("MatReqQty")) & ","
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_ReqQtyCUnitID")) & "',"
                    sScript_CS &= "" & Val(dr(D).Item("MatAllocateQty")) & ","
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_AUnitID")) & "',"
                    sScript_CS &= "" & Val(dr(D).Item("Mat_IsColor")) & ","
                    sScript_CS &= "" & Val(dr(D).Item("Mat_IsWidth")) & ","
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_ColorID")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_ColorDS")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("Mat_Width")) & "',"

                    sScript_CS &= "" & Val(dr(D).Item("InHandStock")) & ","
                    sScript_CS &= "'" & Trim(dr(D).Item("InHandStockUnitID")) & "',"
                    sScript_CS &= "'" & Trim(dr(D).Item("InHandStockUnitDS")) & "',"
                    sScript_CS &= "" & Val(dr(D).Item("MatAddType")) & ","
                    sScript_CS &= "" & Val(dr(D).Item("MatStatus")) & ","
                    sScript_CS &= "" & Val(dr(D).Item("MRPStatus")) & ","
                    sScript_CS &= "" & Val(dr(D).Item("IsSelected")) & ","
                    sScript_CS &= "" & Val(dr(D).Item("MatRate")) & ""
                    sScript_CS &= ")" & vbNewLine
                Next


            End If


            Return sScript_CS
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/BuyerEaseBH.POMaterialAllocationEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJSX", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScriptsX.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("POMaterialAllocationJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/POMaterialAllocation/POMaterialAllocation.js")

            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('POMaterialAllocationEntry', POMaterialAllocationEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False) & vbNewLine)



            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            'Material Type Script Bind
            sbScript.Append(" CommonParam('" & sMaterialTypeString & "'," & Val(sAllocation_Status) & "); " & vbNewLine)
            If intMode > 0 Then
                For Type = 0 To dtMaterialType.Rows.Count - 1
                    Dim MatTypeID, MatTypeName As String
                    MatTypeID = Trim(dtMaterialType.Rows(Type)("MainID"))
                    MatTypeName = Trim(dtMaterialType.Rows(Type)("MainDescr"))
                    sbScript.Append(BuildClientSideScript_MatType(MatTypeID, MatTypeName) & vbNewLine)
                Next

            End If
            'Material Type Script Bind
            If intMode > 0 Then
                sbScript.Append(BuildClientSideScript_MRPListing() & vbNewLine)
            End If


            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------



            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

        Protected Function BuildClientSideScript_MRPListing() As String
            Dim dr_E(), dr_M(), dr_ImportMat() As DataRow : Dim sMatList, sScript, sMatList_Y As String
            sScript = "" : sMatList = "" : sMatList_Y = ""
            If Val(sAllocation_Status) = 70 Then
                For R = 0 To dr_AllocatedMat.Length - 1
                    sMatList_Y = ""
                    dr_M = dtItemMaterial.Select(" MRP_RowID='" & Trim(dr_AllocatedMat(R).Item("MRPID")) & "' And Isnull(MatStatus,0)=1 ")
                    If dr_M.Length < 1 Then Continue For
                    For L = 0 To dr_M.Length - 1
                        If sMatList_Y <> "" Then sMatList_Y &= "!"
                        sMatList_Y &= Trim(dr_M(L).Item("RowID")) '0 Allocation DTL RowID
                        sMatList_Y &= "^" & Trim(dr_M(L).Item("MRP_RowID")) '1 
                        sMatList_Y &= "^" & Trim(dr_M(L).Item("Mat_TypeID")) '2 ItemTypeID
                        sMatList_Y &= "^" & Val(dr_M(L).Item("MatAddType")) '3
                        sMatList_Y &= "^" & Trim(dr_M(L).Item("MRP_CSRowID")) '4
                        sMatList_Y &= "^" & Trim(dr_M(L).Item("POMRPRWID")) '5
                        sMatList_Y &= "^" & Trim(dr_M(L).Item("MaterialID")) '6
                        sMatList_Y &= "^" & Trim(dr_M(L).Item("Mat_Descr")) '7
                        sMatList_Y &= "^" & Val(dr_M(L).Item("MatAllocateQty")) '8
                    Next

                    sScript &= " MRP_ReleaseArray("
                    sScript &= "'" & Trim(dr_AllocatedMat(R).Item("MRPID")) & "',"
                    sScript &= "'" & Trim(dr_AllocatedMat(R).Item("I_ItemNo")) & "',"
                    sScript &= "" & Val(dr_M.Length) & ","
                    sScript &= "'" & sMatList_Y & "'"
                    sScript &= "); " & vbNewLine
                Next
            End If


            If Val(sAllocation_Status) = 0 Then
                dr_E = dt_POItemMRPList.Select(" IsMRPExist > 0 ")
                For R = 0 To dr_E.Length - 1 '
                    sScript &= " MRPExistsArrayBind(0,"
                    sScript &= "'" & Trim(dr_E(R).Item("MRPID")) & "',"
                    sScript &= "'" & Trim(dr_E(R).Item("D_RowID")) & "',"
                    sScript &= "'" & Trim(dr_E(R).Item("D_ItemID")) & "',"
                    sScript &= "'" & Trim(dr_E(R).Item("I_ItemNo")) & "',"
                    sScript &= "" & Val(dr_E(R).Item("D_OrderQty")) & ","
                    sScript &= "'" & Trim(dr_E(R).Item("I_Particulars")) & "'"
                    sScript &= "); " & vbNewLine
                Next


                dr_ImportMat = dt_POItemMRPList.Select("1=1", " MRPStatus Desc,MRPID Desc")

                For R = 0 To dr_ImportMat.Length - 1
                    dr_M = dt_POMRPData.Select("MRP_ID='" & Trim(dr_ImportMat(R).Item("MRPID")) & "' And ExitsFlag=0 ")
                    'If dr_M.Length < 1 Then Continue For
                    sMatList = ""
                    For L = 0 To dr_M.Length - 1
                        If sMatList <> "" Then sMatList &= "!"
                        sMatList &= Trim(dr_M(L).Item("MRP_ID")) '0
                        sMatList &= "^" & Val(dr_M(L).Item("Mat_Type")) '1
                        sMatList &= "^" & Trim(dr_M(L).Item("ItemTypeID")) '2 ItemTypeID
                        sMatList &= "^" & Trim(dr_M(L).Item("CS_RowID")) '3
                        sMatList &= "^" & Trim(dr_M(L).Item("RW_RowID")) '4

                        sMatList &= "^" & Trim(dr_M(L).Item("Mat_ID")) '5
                        sMatList &= "^" & Trim(dr_M(L).Item("Mat_CatID")) '6
                        sMatList &= "^" & Trim(dr_M(L).Item("Mat_Descr")) '7
                        sMatList &= "^" & Val(dr_M(L).Item("Mat_Qty")) '8

                        sMatList &= "^" & Val(dr_M(L).Item("IsColor")) '9
                        sMatList &= "^" & Val(dr_M(L).Item("IsWidth")) '10
                        sMatList &= "^" & Trim(dr_M(L).Item("Mat_ColorID")) '11
                        sMatList &= "^" & Trim(dr_M(L).Item("Mat_ColorDS")) '12
                        sMatList &= "^" & Trim(dr_M(L).Item("Mat_Width")) '13
                        sMatList &= "^" & Trim(dr_M(L).Item("CUnitID")) '14 CUnit
                        sMatList &= "^" & Val(dr_M(L).Item("InHandStock")) '15 Qty InHandStock
                        sMatList &= "^" & Trim(dr_M(L).Item("InHandStockUnitID")) '16 InHandStock UnitID
                        sMatList &= "^" & Trim(dr_M(L).Item("InHandStockUnitDS")) '17 InHandStock UnitDS

                    Next


                    sScript &= " MRPNotExistsArrayBind(1,"
                    sScript &= "'" & Trim(dr_ImportMat(R).Item("D_RowID")) & "',"
                    sScript &= "'" & Trim(dr_ImportMat(R).Item("MRPID")) & "',"
                    sScript &= "'" & Trim(dr_ImportMat(R).Item("MRPStatus")) & "',"
                    sScript &= "'" & Trim(dr_ImportMat(R).Item("D_ItemID")) & "',"
                    sScript &= "'" & Trim(dr_ImportMat(R).Item("I_ItemNo")) & "',"
                    sScript &= "" & Val(dr_ImportMat(R).Item("D_OrderQty")) & ","
                    sScript &= "'" & FrontObject.FixJSText(Trim(dr_ImportMat(R).Item("I_Particulars"))) & "',"
                    sScript &= "'" & sMatList & "'"
                    sScript &= "); " & vbNewLine

                Next
            End If
            Return sScript
        End Function
#End Region
    End Class

End Namespace
