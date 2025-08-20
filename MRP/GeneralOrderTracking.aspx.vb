Imports System.IO
Namespace BuyerEaseBH

    Partial Class GeneralOrderTracking
        Inherits System.Web.UI.Page
        Protected CommonFxn As CommonLayer.Common
        Private FrontObject As BuyerEaseBH.FrontCommon
        Private dtHdr, dtBOM, dtProcess, dtProduction, dtInputOutput As DataTable
        Private intPageSize, intSelectedPage, intTotalPages, IntDtFormat, intOpenMode As Integer
        Protected strQry, strOptionID, strpRowId, strRemoveStatus, strRefURL, strValue, strAnchorVPOEntry As String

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            ' ----- Initialize Form Variables ----------------------------------
            Ajax.Utility.RegisterTypeForAjax(GetType(GeneralOrderTracking))

            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strpRowId = Request("MRPID")

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            ' ------------------------------------------------------------------

            ' ----- Load Data --------------------------------------------------
            FillData()
            ' ------------------------------------------------------------------

            Me.Title = "General Order Tracking"

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim ds As New DataSet
            Dim strQuery As String

            ' ------ Load Header Data ---------------------------------------------
            strQuery = "Select  'General Order Tracking' as ReportName, " & _
                "PO.pRowID As POID,PO.POType,Isnull(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As BuyerPONo,PO.BuyerPODt,PO.ReciptDate,Isnull(PO.IIPONo,'') As IIPONo,Isnull(PO.CompanyID,'') AS CompanyID,Isnull(PO.CustomerID,'') As CustomerID, " & _
                "Isnull(PO.DeptID,'') As DeptID,Isnull(PO.BuyerID,'') As BuyerID,Isnull(PO.CurrencyID,'') As CurrencyID,Isnull(PO.VendorID,'') As VendorID,Isnull(PO.QRID,'') As QRID,Isnull(PO.LRID,'') As LRID, " & _
                "IsNull(Ven.DisplayName,'') As VendorDS,IsNull(Cus.DisplayName,'') As CustomerDS,ISNULL(Com.DisplayName,'') As CompanyDS,ISNULL(Buyer.DisplayName,'') As BuyerDS, " & _
                "" & _
                ""
            strQuery &= "POIHDR.pRowID As POIHdr_RowID,Isnull(POIHDR.UnitID,'') As UnitID,Isnull(POIUnit.MainDescr,'') As UnitDS,Isnull(POIHDR.SizeGroupID,'') As SizeGroupID,Isnull(gdSz.MainDescr,'') As SizeGroupDS, " & _
                "Isnull(POIHDR.ItemSet,'') As ItemSet,Isnull(POIHDR.CustomerItemRef,'') As CustomerItemRef,Isnull(POIHDR.CustomerItemDescr,'') As CustomerItemDescr,POIHDR.BarCodeCaption+' '+ POIHDR.UPCNo as UPCNo, " & _
                ""
            strQuery &= "POIDTL.pRowID As POIDTL_RowID,POIDTL.ItemID As POIDTL_ItemID,POIDTL.ColorID As POIDTL_ColorID,POIDTL.QtySet As POIDTL_QtySet,POIDTL.OrderQty As POIDTL_OrderQty,POIDTL.StartDt, POIDTL.EndDt, " & _
                "ISNULL(Itm.ItemNo,'') As ItemNo, ISNULL(Itm.ItemDescr,'') As ItemDescr,ISNULL(ItmColor.MainDescr,'') As ColorDS,ISNULL(Itm.ImageName,'') As ItemImageName,Convert(image,null) As ItemImage,Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As ItemCode, " & _
                "ISNULL(GenP.MainDescr,'') As ProdDS,ISNULL(GenSC.MainDescr,'') As SubCatgDS,ISNULL(GenC.MainDescr,'') As CatgDS, "
            strQuery &= "MRP.pRowID As MRP_RowID,Isnull(MRP.POItemQty,0) As MRP_POItemQty,Isnull(MRP.POItemUnit,'') As MRP_POItemUnit, " & _
              "Isnull(MRP.ItemQty,0) As MRP_ItemQty,Isnull(MRP.ItemUnit,'') As MRP_ItemUnit,Isnull(MRPIUnit.MainDescr,'') As MRP_ItemUnitDS,Isnull(MRP.OverageQty,0) As MRP_OverageQty " & _
              ""
            strQuery &= " from POMRPHDR MRP " & _
              "Inner Join POItemDtl POIDTL on POIDTL.pRowID=MRP.POItemDtlID " & _
              "Inner Join POItemHdr POIHDR on POIHDR.pRowID=POIDTL.POItemHdrID " & _
              "Inner Join POHDR PO on PO.pRowID=POIHDR.POID " & _
              "Inner Join AssoHeader Ven on Ven.pRowID = PO.VendorID " & _
              "Inner Join AssoHeader Cus on Cus.pRowID = PO.CustomerID " & _
              "Left Join AssoHeader Com on Com.pRowID = PO.CompanyID " & _
              "Left Join ItemMst Itm on Itm.pRowID = POIDTL.ItemID " & _
              "Left join GenMst ItmColor On ItmColor.pGenRowID = POIDTL.ColorID And ItmColor.GenID = '010' " & _
              "Left Join AssoContact Buyer on Buyer.pRowID = PO.BuyerID And Buyer.AssoMainID = '01' " & _
              "Left Join GenMst POIUnit On POIUnit.pGenRowID=Isnull(POIHDR.UnitID,'') And POIUnit.GenID='050' " & _
              "Left Join GenMst MRPIUnit On MRPIUnit.pGenRowID=Isnull(MRP.ItemUnit,'') And MRPIUnit.GenID='050' " & _
              "Left join GenMst gdSz On gdSz.pGenRowID = ISNULL(POIHDR.SizeGroupID,Itm.SizeGroupID) And gdSz.GenID='025' " & _
              "Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
              "Left outer join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID ='020' " & _
              "Left outer join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID ='015' " & _
              " "
            strQuery &= "Where MRP.pRowID='" & Trim(strpRowId) & "' "



            strQuery &= "       " & Chr(253) & "            "


            ' --------------------------------------------BOM Detail----------------------------------------
            strQuery &= "Select Mat.ItemTypeID, ISNULL(Mat.CategoryID,'') As CategoryID, Mat.pRowID As MaterialID, MRP.pRowID As MRP_RowID,CS.pRowID As CS_RowID,'' As RW_RowID,0 As Mat_Type,'Material' As Mat_TypeDS,CS.MaterialID As Mat_ID,Isnull(CS.ColorID,'')  AS Mat_ColorID,"
            strQuery &= "Isnull(CS.MaterialWidth,0) As Mat_Width,Isnull(CS.CUnitID,'') As Mat_UnitID,Isnull(CS.TotalConsumptionQty,0) As Mat_ReqQty,"
            strQuery &= "Isnull(Mat.ItemNo,'') As Mat_No,Isnull(Mat.ItemDescr,'') As Mat_DS,Isnull(Mat.CategoryDS,'') As Mat_CatDS,ISNULL(Color.MainDescr,'') As Mat_ColorDS,Isnull(CUnit.MainDescr,'') As Mat_UnitDS,'' As Mat_Remark,"
            'Order Qty In SPO
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(Ref.ActualRefQty,0)),0) from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Where Hdr.VPOTypeID='01' And Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=0 " & _
                "),0) As OrderedQty, "
            'VPOHdrID
            strQuery &= "Isnull((Select Max(Hdr.pRowID) from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Where Hdr.VPOTypeID='01' And Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=0 " & _
                "),'') As VPOHdrID, "
            'Cancelled Qty In SPO
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Where Hdr.VPOTypeID='01' And Hdr.Status='50' " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=0 " & _
                "),0) As CancelledQty, "
            'Received Qty In SPO
            strQuery &= "Isnull((Select (Case When Isnull(Sum(Isnull(CPDtl.Qty,0)),0)>Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Then " & _
                "Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Else Isnull(Sum(Isnull(CPDtl.Qty,0)),0) End) As ReceivedQty from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='01' And CHdr.Status='70' And  Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=0 " & _
                "),0) As ReceivedQty, "
            'VPOItemDtlID
            strQuery &= "Isnull((Select Top 1 DTL.pRowID from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='01' And CHdr.Status='70' And  Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=0 " & _
                "),0) As VPOItemDtlID, "
            'StockIN Qty In SPO
            strQuery &= "Isnull((Select (Case When Isnull(Sum(Isnull(CPDtl.AcceptedQty,0)),0)>Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Then " & _
                "Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Else Isnull(Sum(Isnull(CPDtl.AcceptedQty,0)),0) End) As ReceivedQty from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='01' And CHdr.Status='70' And  Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=0 " & _
                "),0) As StockIN, "
            'StockOut Qty In SPO
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(CPDtl.Qty,0)),0) As StockOutQty " & _
                " From VPOMRPRef Ref " & _
                " Inner Join VPOInputMaterialDtl VInp on VInp.VPOMRPRefID=Ref.pRowID Inner Join VPOHdr Hdr on Hdr.pRowID=Isnull(Ref.VPOHdrID,'') " & _
                " Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VInp.pRowID Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                " Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                " Where Hdr.VPOTypeID in ('31','36') And CHdr.Status='70' And  " & _
                " Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                " And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=0 " & _
                " ),0) As StockOut,"
            strQuery &= "Isnull(( Select SUM(Isnull(CDTL.Qty,0)) As Returned from ChallanHdr CHdr " & _
                "Inner Join ChallanDtl CDTL on CDTL.ChallanHdrID= CHdr.pRowID Inner Join ChallanDtl RCDTL on RCDTL.prowid=CDTL.ChallanDTLID " & _
                "Inner Join ChallanHdr RCHDR on RCHDR.prowid=RCDTL.ChallanHdrID Inner Join ChallanPODTL RCPDTL on RCPDTL.ChallanDTLID=RCDTL.prowid " & _
                "Inner Join VPOItemDtl VDTL on VDTL.pRowID=Isnull(RCPDTL.VPOItemDtlID,'') Inner Join VPOMRPRef VRef on VDTL.pRowID=Isnull(VRef.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr VHDR on VHDR.pRowID=VDTL.VPOHDRID " & _
                "Where CHdr.TrxType='33' And RCHDR.TrxType='13' And VRef.MRPCostSheetID=CS.pRowID " & _
                "),0) As ReturnedQty,"
            strQuery &= "0 As IssueBal "
            strQuery &= "from POMRPCostSheet CS "
            strQuery &= "Inner Join POMRPHDR MRP on MRP.pRowID=CS.POMRPHDRID Inner Join POItemDtl POItem on POItem.pRowID=MRP.POItemDtlID  "
            strQuery &= "Inner Join vwMaterialMst Mat on Mat.pRowID=CS.MaterialID  "
            strQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Isnull(CS.CUnitID,'') And CUnit.GenID='050'  "
            strQuery &= "Left join GenMst Color On Color.pGenRowID = Isnull(CS.ColorID,'') And Color.GenID = '010'  "
            strQuery &= "Where  MRP.pRowID='" & Trim(strpRowId) & "' And CS.RecEnable=1 And  CS.ComponentType=1  And CS.Buy=0 "

            strQuery &= " Union "

            strQuery &= "Select Mat.ItemTypeID As ItemTypeID, ISNULL(Mat.CategoryID,'') As CategoryID, Mat.pRowID As MaterialID, MRP.pRowID As MRP_RowID,CS.pRowID AS CS_RowID,RW.pRowID AS RW_RowID,1 As Mat_Type,'Raw Material' As Mat_TypeDS,RW.RMaterialID As Mat_ID,Isnull(RW.ColorID,'')  AS Mat_ColorID, "
            strQuery &= "Isnull(RW.Width,0) As Mat_Width,Isnull(RW.CUnitID,'') As Mat_UnitID,Isnull(RW.ReqTotalQty,0) As Mat_ReqQty, "
            strQuery &= "Isnull(Mat.ItemNo,'') As Mat_No,Isnull(Mat.ItemDescr,'') As Mat_DS,Isnull(Mat.CategoryDS,'') As Mat_CatDS,ISNULL(Color.MainDescr,'') As Mat_ColorDS,Isnull(CUnit.MainDescr,'') As Mat_UnitDS,Isnull(OutMat.ItemDescr,'') As Mat_Remark, "
            'Order Qty In SPO
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(Ref.ActualRefQty,0)),0) As OrderedQty from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Where Hdr.VPOTypeID='01' And Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=1 And Isnull(Ref.MRPRawMaterialID,'')=RW.pRowID " & _
                "),0) As OrderedQty,"
            'VPOHdrID
            strQuery &= "Isnull((Select Max(Hdr.pRowID) from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Where Hdr.VPOTypeID='01' And Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=1 And Isnull(Ref.MRPRawMaterialID,'')=RW.pRowID " & _
                "),'') As VPOHdrID,"

            'Cancelled Qty In SPO
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Where Hdr.VPOTypeID='01' And Hdr.Status='50' " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=1 And Isnull(Ref.MRPRawMaterialID,'')=RW.pRowID " & _
                "),0) As CancelledQty, "
            'Received Qty In SPO
            strQuery &= "Isnull((Select (Case When Isnull(Sum(Isnull(CPDtl.Qty,0)),0)>Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Then " & _
                "Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Else Isnull(Sum(Isnull(CPDtl.Qty,0)),0) End) As ReceivedQty  from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='01' And CHdr.Status='70' And  " & _
                "Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=1 And Isnull(Ref.MRPRawMaterialID,'')=RW.pRowID " & _
                "),0) As ReceivedQty,"
            'VPOItemDtlID
            strQuery &= "Isnull((Select Distinct DTL.pRowID from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='01' And CHdr.Status='70' And  " & _
                "Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=1 And Isnull(Ref.MRPRawMaterialID,'')=RW.pRowID " & _
                "),0) As VPOItemDtlID,"
            'StockIN Qty In SPO
            strQuery &= "Isnull((Select (Case When Isnull(Sum(Isnull(CPDtl.AcceptedQty,0)),0)>Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Then " & _
                "Isnull(Sum(Isnull(Ref.MaterialQty,0)),0) Else Isnull(Sum(Isnull(CPDtl.AcceptedQty,0)),0) End) As ReceivedQty  from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='01' And CHdr.Status='70' And  " & _
                "Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                "And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=1 And Isnull(Ref.MRPRawMaterialID,'')=RW.pRowID " & _
                "),0) As StockIN,"
            'StockOut Qty In SPO
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(CPDtl.Qty,0)),0) As StockOutQty from VPOMRPRef Ref " & _
                "Inner Join VPOItemDtl DTL on DTL.pRowID=Isnull(Ref.VPOItemDtlID,'') " & _
                "inner Join VPORawMaterial VRW On VRW.VPOItemDtlID=DTL.pRowID Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VRW.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='11' And CHdr.Status='70' And  " & _
                "Hdr.Status=(Case When Isnull(Hdr.ApprovalStatus,0)=2 Then '70' Else '20' End) " & _
                " And Ref.MRPCostSheetID=CS.pRowID And Isnull(Ref.MRPRefType,0)=1 And Isnull(Ref.MRPRawMaterialID,'')=RW.pRowID " & _
                "),0) As StockOut,"

            strQuery &= "0 As ReturnedQty,0 As IssueBal "
            strQuery &= "from POMRPRawMaterial RW "
            strQuery &= "Inner Join POMRPCostSheet CS on CS.pRowID=RW.POMRPCSID "
            strQuery &= "Inner Join POMRPHDR MRP on MRP.pRowID=CS.POMRPHDRID Inner Join POItemDtl POItem on POItem.pRowID=MRP.POItemDtlID "
            strQuery &= "Inner Join vwMaterialMst Mat on Mat.pRowID=RW.RMaterialID "
            strQuery &= "Inner Join vwMaterialMst OutMat on OutMat.pRowID=CS.MaterialID  "
            strQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Isnull(RW.CUnitID,'') And CUnit.GenID='050' "
            strQuery &= "Left join GenMst Color On Color.pGenRowID = Isnull(RW.ColorID,'') And Color.GenID = '010'  "
            strQuery &= "Where  MRP.pRowID='" & Trim(strpRowId) & "' And CS.RecEnable=1 And  CS.ComponentType=1 And RW.recEnable=1 And CS.Buy=1"



            'Process Detail
            strQuery &= "       " & Chr(253) & "            "


            strQuery &= "Select VDTL.pRowID As VPOItemDtlID, Mat.ItemTypeID As ItemTypeID, ISNULL(Mat.CategoryID,'') As CategoryID, Mat.pRowID As MaterialID, CS.POMRPHDRID As MRP_RowID,VHDR.pRowID As VHDR_RowID,Isnull(VHDR.IIVPONO,'') As IIVPONO,VHDR.VPODate,VDTL.ItemID As Mat_ID,Isnull(Mat.ItemNo,'') As Mat_No, "
            strQuery &= "Isnull(Mat.ItemDescr,'') As Mat_DS,VDTL.ColorID,ISNULL(Color.MainDescr,'') As ColorDS,VDTL.SIzeID As Width,(Select [dbo].[VPOPROCESSACTIVITY](VDTL.pRowID,0)) As Process, "
            strQuery &= "/*Isnull(Ref.MaterialQty,0) As OrderQty,*/ ISNULL(VDTL.OrderQty,0) As OrderQty, Isnull(CS.CUnitID,'') As UnitID,Isnull(CUnit.MainDescr,'') As UnitDS,Isnull(CS.TotalConsumptionQty,0) As ProgrammedQty, "
            strQuery &= "IsNull(( " & _
                "Select Isnull(Sum(Isnull(CPDtl.Qty,0)),0) From VPOItemDtl Dtl " & _
                "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
                "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID='11' And CHdr.Status='70' And CHdr.TrxType='13' And Dtl.pRowID=VDTL.pRowID " & _
                "),0) As ReceivedQty, "
            strQuery &= "IsNull(( " & _
              "Select Isnull(Sum(Isnull(CPDtl.PhysicalQty,0)),0) From VPOItemDtl Dtl " & _
              "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
              "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
              "Where Hdr.VPOTypeID='11' And CHdr.Status='70' And CHdr.TrxType='13' And Dtl.pRowID=VDTL.pRowID " & _
              "),0) As PhysicalQty, "
            strQuery &= "IsNull(( " & _
              "Select Isnull(Sum(Isnull(CPDtl.AcceptedQty,0)),0) From VPOItemDtl Dtl " & _
              "Inner Join VPOHdr Hdr on Hdr.pRowID=DTL.VPOHdrID Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=DTL.pRowID " & _
              "Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
              "Where Hdr.VPOTypeID='11' And CHdr.Status='70' And CHdr.TrxType='13' And Dtl.pRowID=VDTL.pRowID " & _
              "),0) As AcceptedQty, "
            strQuery &= "0 As CancelledQty,0 As RejectedQty,0 As BalanceQty,0 As ReprocessIssueQty,0 As Shortage "
            strQuery &= "from VPOItemDtl VDTL "
            strQuery &= "Inner Join VPOHdr VHDR on VHDR.pRowId=VDTL.VPOHdrID "
            strQuery &= "Inner Join VPOMRPRef Ref on Ref.VPOItemDtlID=VDTL.pRowID "
            strQuery &= "Inner Join POMRPCostSheet CS on CS.pRowID=Isnull(Ref.MRPCostSheetID,'') "
            strQuery &= "Inner Join vwMaterialMst Mat on Mat.pRowID=CS.MaterialID  "
            strQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Isnull(CS.CUnitID,'') And CUnit.GenID='050'  "
            strQuery &= "Left join GenMst Color On Color.pGenRowID = Isnull(CS.ColorID,'') And Color.GenID = '010' "
            strQuery &= "Where VHDR.VPOTypeID='11' And CS.ComponentType=1 And CS.Buy=1 And CS.recEnable=1 "
            strQuery &= "And CS.POMRPHDRID='" & Trim(strpRowId) & "' "


            'Production Detail
            strQuery &= "       " & Chr(253) & "            "


            strQuery &= "Select CS.POMRPHDRID As MRP_RowID,VHDR.pRowID As VHDR_RowID,Isnull(VHDR.IIVPONO,'') As IIVPONO,VHDR.VPODate,CS.ComponentID,Isnull(Activity.MainDescr,'') As ComponentDS "
            strQuery &= "from VPOHdr VHDR "
            strQuery &= "Inner Join VPOMRPRef Ref on Ref.VPOHdrID=VHDR.pRowID "
            strQuery &= "Inner Join POMRPCostSheet CS on CS.pRowID=Isnull(Ref.MRPCostSheetID,'') "
            strQuery &= "Left Join GenMst Activity on Activity.pGenRowID=CS.ComponentID And Activity.GenID = '045' And Activity.numVal3 = 3 "
            strQuery &= "Where VHDR.VPOTypeID='31' And CS.ComponentType=2 And CS.recEnable=1  "
            strQuery &= "And CS.POMRPHDRID='" & Trim(strpRowId) & "' "


            strQuery &= "       " & Chr(253) & "            "


            'Input Detail
            strQuery &= "Select  "
            strQuery &= "I.VHDR_RowID,Isnull(I.MaterialID,'') As Inp_MatID,I.Mat_Code As Inp_MatCode,Isnull(I.Mat_DS,'') As Inp_MatDS,Isnull(I.ProgrammedQty,'') As Inp_ProgrammedQty,Isnull(I.IssuedQty,'') As Inp_IssuedQty, "
            strQuery &= "Isnull(O.VHDR_RowID,'') As O_VHDRID,Isnull(O.MaterialID,'')As Out_MatID,Isnull(O.Mat_Code,'') As Out_MatCode,Isnull(O.Mat_DS,'') As Out_MatDS, "
            strQuery &= "O.ProgrammedQty  As Out_ProgrammedQty,O.ReceivedQty As Out_ReceivedQty, "
            strQuery &= "O.PhysicalQty As Out_PhysicalQty,O.AcceptedQty As Out_AcceptedQty, O.VPOOutputpRowID, I.VPOInputpRowID, I.NumVal "

            strQuery &= "From ( "
            strQuery &= "Select Dense_rank() over (partition by VHDR_RowID order by MaterialID) As DNO,* From ( "
            strQuery &= "Select VHDR.pRowID As VHDR_RowID,VInp.pRowID As VPOInputpRowID, 0 As NumVal, VInp.MaterialID,Isnull(Mat.ItemNo,'') As Mat_No,Isnull(Mat.ItemNo,'') As Mat_Code,Isnull(Mat.ItemDescr,'') As Mat_DS,Isnull(MRPIn.Quantity,0) As ProgrammedQty, "
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(CPDtl.Qty,0)),0) From VPOInputMaterialDtl VInp1 " & _
                "Inner Join VPOMRPRef Ref on Ref.pRowID=VInp1.VPOMRPRefID Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VInp1.pRowID Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID in ('31') And CHdr.Status='70' And CHdr.TrxType='24' And VInp1.pRowID= VInp.pRowID " & _
                "),0) As IssuedQty "
            strQuery &= "from VPOHdr VHDR "
            strQuery &= "Inner Join VPOMRPRef Ref on Ref.VPOHdrID=VHDR.pRowID "
            strQuery &= "Inner Join POMRPCostSheet CS on CS.pRowID=Isnull(Ref.MRPCostSheetID,'') "
            strQuery &= "Inner Join VPOInputMaterialDtl VInp on VInp.VPOMRPRefID=Ref.pRowID "
            strQuery &= "Inner Join POMRPInputMaterial MRPIn on MRPIn.pRowID=VInp.MRPInputMaterialID "
            strQuery &= "Inner Join vwMaterialMst Mat on Mat.pRowID=VInp.MaterialID "
            strQuery &= "Where VHDR.VPOTypeID='31' And CS.ComponentType=2 And VInp.Numval1=0 And CS.recEnable=1 "
            strQuery &= "And CS.POMRPHDRID='" & Trim(strpRowId) & "' "

            strQuery &= " Union "

            strQuery &= "Select VHDR.pRowID As VHDR_RowID,VInp.pRowID As VPOInputpRowID,1 As NumVal, VInp.MaterialID,Isnull(Itm.ItemNo,'') As Mat_No,Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As Mat_Code, "
            strQuery &= "Isnull(Itm.ItemDescr,'') As Mat_DS,Isnull(MRPIn.Quantity,0) As ProgrammedQty, "
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(CPDtl.Qty,0)),0) From VPOInputMaterialDtl VInp1 " & _
                "Inner Join VPOMRPRef Ref on Ref.pRowID=VInp1.VPOMRPRefID Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VInp1.pRowID Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID in ('31') And CHdr.Status='70' And CHdr.TrxType='24' And VInp1.pRowID= VInp.pRowID " & _
                "),0) As IssuedQty "
            strQuery &= "from VPOHdr VHDR "
            strQuery &= "Inner Join VPOMRPRef Ref on Ref.VPOHdrID=VHDR.pRowID "
            strQuery &= "Inner Join POMRPCostSheet CS on CS.pRowID=Isnull(Ref.MRPCostSheetID,'') "
            strQuery &= "Inner Join VPOInputMaterialDtl VInp on VInp.VPOMRPRefID=Ref.pRowID "
            strQuery &= "Inner Join POMRPInputMaterial MRPIn on MRPIn.pRowID=VInp.MRPInputMaterialID "
            strQuery &= "Left Join ItemMst Itm on Itm.pRowID=VInp.MaterialID "
            strQuery &= "Where VHDR.VPOTypeID='31' And CS.ComponentType=2 And VInp.Numval1=1 And CS.recEnable=1 "
            strQuery &= "And CS.POMRPHDRID='" & Trim(strpRowId) & "' "
            strQuery &= ") As T "

            strQuery &= ") As I "

            strQuery &= "Full Outer Join "

            'Output Detail
            strQuery &= " ( "

            strQuery &= "Select "
            strQuery &= "Dense_rank() over (partition by VHDR.pRowID order by VOut.MaterialID) As DNO,"
            strQuery &= "VHDR.pRowID As VHDR_RowID,VOut.MaterialID,Isnull(Itm.ItemNo,'') As Mat_No, VOut.pRowID As VPOOutputpRowID, "
            strQuery &= "Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') As Mat_Code, "
            strQuery &= "Isnull(Itm.ItemDescr,'') As Mat_DS,Isnull(MRPOut.Quantity,0) As ProgrammedQty,Isnull(VOut.Qty,0) As OrderQty, "
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(CPDtl.Qty,0)),0) " & _
                "From VPOOutputMaterialDtl VOut1 " & _
                "Inner Join VPOMRPRef Ref on Ref.pRowID=VOut1.VPOMRPRefID Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
                "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VOut1.pRowID Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
                "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
                "Where Hdr.VPOTypeID in ('31') And CHdr.Status='70' And CHdr.TrxType='14' " & _
                "And VOut1.pRowID=VOut.pRowID " & _
                " ),0) As ReceivedQty,"
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(CPDtl.PhysicalQty,0)),0) " & _
              "From VPOOutputMaterialDtl VOut1 " & _
              "Inner Join VPOMRPRef Ref on Ref.pRowID=VOut1.VPOMRPRefID Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
              "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VOut1.pRowID Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
              "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
              "Where Hdr.VPOTypeID in ('31') And CHdr.Status='70' And CHdr.TrxType='14' " & _
              "And VOut1.pRowID=VOut.pRowID " & _
              " ),0) As PhysicalQty,"
            strQuery &= "Isnull((Select Isnull(Sum(Isnull(CPDtl.AcceptedQty,0)),0) " & _
              "From VPOOutputMaterialDtl VOut1 " & _
              "Inner Join VPOMRPRef Ref on Ref.pRowID=VOut1.VPOMRPRefID Inner Join VPOHdr Hdr on Hdr.pRowID=Ref.VPOHdrID " & _
              "Inner Join ChallanPODtl CPDtl on Isnull(CPDtl.VPOInputItemDtlID,'')=VOut1.pRowID Inner Join ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID " & _
              "Inner Join ChallanHdr CHdr on CHdr.pRowID=CDtl.ChallanHdrID " & _
              "Where Hdr.VPOTypeID in ('31') And CHdr.Status='70' And CHdr.TrxType='14' " & _
              "And VOut1.pRowID=VOut.pRowID " & _
              " ),0) As AcceptedQty "

            strQuery &= "from VPOHdr VHDR "
            strQuery &= "Inner Join VPOMRPRef Ref on Ref.VPOHdrID=VHDR.pRowID "
            strQuery &= "Inner Join POMRPCostSheet CS on CS.pRowID=Isnull(Ref.MRPCostSheetID,'') "
            strQuery &= "Inner Join VPOOutputMaterialDtl VOut on VOut.VPOMRPRefID=Ref.pRowID "
            strQuery &= "Inner Join POMRPOutputMaterial MRPOut on MRPOut.pRowID=VOut.MRPOutputMaterialID "
            strQuery &= "Left Join ItemMst Itm on Itm.pRowID=VOut.MaterialID "
            strQuery &= "Where VHDR.VPOTypeID='31' And CS.ComponentType=2  "
            strQuery &= "And CS.POMRPHDRID='" & Trim(strpRowId) & "' "

            strQuery &= " ) As O on O.DNO=I.DNO   And   I.VHDR_RowID=O.VHDR_RowID "


            ds = CommonFxn.GetData(strQuery)
            dtHdr = ds.Tables(0)
            dtBOM = ds.Tables(1)
            dtProcess = ds.Tables(2)
            dtProduction = ds.Tables(3)
            dtInputOutput = ds.Tables(4)
            ' =========================================================================================================

        End Sub
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dtHdr) OrElse dtHdr.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Header ------------------------------------------------------------------
            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%' rowspan=2 align='Left' valign='middle' class=' Bold questext2 BorderLeft BorderRight BorderTop'>&nbsp;Buyer&nbsp;</td>")
            Response.Write("<td nowrap rowspan=2  colspan=5 align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("CustomerDs")) & "&nbsp;</td>")
            Response.Write("<td nowrap align='Left' valign='middle' class=' Bold questext2 BorderRight BorderTop'>&nbsp;Order No.&nbsp;</td>")
            Response.Write("<td nowrap align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("IIPONo")) & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class='Bold  questext2  BorderRight BorderTop'>&nbsp;Order Date&nbsp;</td>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ReciptDate")) & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td nowrap rowspan=2 align='Left' valign='middle' class=' Bold questext2 BorderLeft BorderRight BorderTop'>&nbsp;Exporter&nbsp;</td>")
            Response.Write("<td nowrap rowspan=2 colspan=5 align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("CompanyDs")) & "&nbsp;</td>")
            Response.Write("<td nowrap align='Left' valign='middle' class='Bold  questext2 BorderRight BorderTop'>&nbsp;Reference No.&nbsp;</td>")
            Response.Write("<td nowrap align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("BuyerPONo")) & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold questext2  BorderRight BorderTop'>&nbsp;Reference Date&nbsp;</td>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("BuyerPODt")) & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr style='height:30px;'>")
            Response.Write("<td nowrap align='Left' valign='middle' class=' Bold questext2  BorderRight BorderTop'>&nbsp;Style&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ItemDescr")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='right' valign='middle' class='Bold  questext2  BorderRight BorderTop'>&nbsp;Category&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("CatgDs")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='right' valign='middle' class='Bold  questext2  BorderRight BorderTop'>&nbsp;Sub Category&nbsp;</td>")
            Response.Write("<td nowrap align='Left' colspan=3 valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("SubCatgDs")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------


            ' ---------------- Gap ---------------------------------------------------------------------
            Response.Write("<tr style='height:30px;' class='BorderTopSilver BorderBottomSilver'>")
            Response.Write("<td nowrap colspan='8' align='right' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------


            ' ---------------- Product Info ------------------------------------------------------------
            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class='Bold  questext2 BorderLeft BorderRight BorderTopSilver'>&nbsp;Product&nbsp;</td>")
            Response.Write("<td nowrap align='Left' colspan=4 valign='middle' class='  questext2 BorderRight BorderTopSilver'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ProdDs")) & "&nbsp;</td>")
            Response.Write("<td nowrap colspan=3 style='height:180px;' rowspan=5 align='right' valign='middle' class=' questext2 BorderRight BorderTopSilver'>")

            ' ----- Load Image -------------------------------------------------
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "Images\" & Trim(dtHdr.Rows(0).Item("ItemImageName"))

            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                   "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & "&Width=180&Height=180"

            Response.Write("<img style='cursor: pointer; max-width:none; margin-bottom:2px' src='" & strValue & "' onclick=window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "Images/" & Trim(dtHdr.Rows(0).Item("ItemImageName")) & "') hspace='0' vspace='0'>")
            ' ------------------------------------------------------------------

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold questext2  BorderRight BorderTop'>&nbsp;Style No.&nbsp;</td>")
            Response.Write("<td nowrap width='10%' colspan=4  align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ItemCode")) & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold questext2  BorderRight BorderTop'>&nbsp;Style Descr.&nbsp;</td>")
            Response.Write("<td nowrap width='10%' colspan=4  align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ItemDescr")) & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class='Bold  questext2  BorderRight BorderTop'>&nbsp;Color&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("ColorDs")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold questext2  BorderRight BorderTop'>&nbsp;Size Group&nbsp;</td>")
            Response.Write("<td nowrap width='10%' colspan=2 align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("SizeGroupDs")) & "&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr style='width:30px;'>")
            Response.Write("<td nowrap align='Left' valign='middle' class=' Bold questext2  BorderRight BorderTop'>&nbsp;Quantity&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("MRP_POItemQty")) & "&nbsp;" & Trim(dtHdr.Rows(0).Item("UnitDs")) & "&nbsp;</td>")
            Response.Write("<td nowrap width='10%' align='Left' valign='middle' class='Bold  questext2 BorderRight BorderTop'>&nbsp;Prod Quantity&nbsp;</td>")
            Response.Write("<td nowrap width='10%' colspan=2 align='Left' valign='middle' class='  questext2 BorderRight BorderTop'>&nbsp;" & Trim(dtHdr.Rows(0).Item("MRP_OverageQty")) & "&nbsp;" & Trim(dtHdr.Rows(0).Item("MRP_ItemUnitDs")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='8' align='right' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr></table>")
            ' ------------------------------------------------------------------------------------------

            PrintBOMDetails()
            PrintProductionDetails()
            PrintProcessDetails()
        End Sub

        Private Sub PrintBOMDetails()
            If IsNothing(dtBOM) OrElse dtBOM.Rows.Count < 1 Then Exit Sub
            Dim strVal As String
            Response.Write("<table cellspacing='0' cellpadding='1' style='margin-top:30px;' width='100%' border='0'>")
            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr style='height:30px;' >")
            Response.Write("<td nowrap width='10%' colspan=13  align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderTopSilver'>&nbsp;BOM DETAILS&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%' rowspan=2  align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Sr. No.&nbsp;</td>")
            Response.Write("<td nowrap align='center' colspan=4 valign='middle' class=' Bold silver questext2 BorderRightSilver BorderTopSilver'>&nbsp;Material Details&nbsp;</td>")
            Response.Write("<td nowrap colspan=7 align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderTopSilver'>&nbsp;Quantity Details&nbsp;</td>")
            Response.Write("<td nowrap rowspan=2 align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Material Type&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr >")
            Response.Write("<td nowrap width='10%' align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Particular&nbsp;</td>")
            Response.Write("<td nowrap width='10%'   align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Color&nbsp;</td>")
            Response.Write("<td nowrap width='10%'   align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Width&nbsp;</td>")
            Response.Write("<td nowrap width='10%'   align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Unit&nbsp;</td>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Programmed&nbsp;</td>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Ordered&nbsp;</td>")
            Response.Write("<td nowrap width='10%'   align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Received&nbsp;</td>")
            Response.Write("<td nowrap width='10%'   align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Stock In&nbsp;</td>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Stock Out&nbsp;</td>")
            Response.Write("<td nowrap width='10%'  align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Returned&nbsp;</td>")
            Response.Write("<td nowrap width='10%'   align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Issue Bal.&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------


            ' ---------------- Details -----------------------------------------------------------------

            For iLoop = 0 To dtBOM.Rows.Count - 1

                Response.Write("<tr style='height:22px;'>")

                ' Sr. No.
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(iLoop + 1)
                Response.Write("</td>")

                ' Particulars
                Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "MATERIALENT" & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("ItemTypeID")) & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("CategoryID")) & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("MaterialID")) & Chr(34) & ")'> " & Trim(dtBOM.Rows(iLoop).Item("Mat_Ds")) & "</a>")
                Response.Write("</td>")

                ' Color
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("Mat_ColorDs")))
                Response.Write("</td>")

                ' Width
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("Mat_ColorDs")))
                Response.Write("</td>")

                ' Unit
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("Mat_UnitDs")))
                Response.Write("</td>")

                ' Programmed Qty
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("Mat_ReqQty")))
                Response.Write("</td>")

                ' Ordered Qty
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                strAnchorVPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & "," & Chr(34) & "302041000" & Chr(34) & "," & Chr(34) & "01" & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & Chr(34) & "32" & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("VPOHdrID")) & Chr(34) & ")"
                If dtBOM.Rows(iLoop).Item("OrderedQty") > 0 Then Response.Write("<a class='questions' href='" & strAnchorVPOEntry & "'>")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("OrderedQty")) & "")
                Response.Write("</a></td>")

                ' Received Qty
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                strVal = "javascript:jsCallMasterForm(" & Chr(34) & "STOCKNAV" & Chr(34) & "," & Chr(34) & "302022000" & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("VPOItemDtlID")) & Chr(34) & "," & Chr(34) & Chr(34) & ",0," & Chr(34) & "11" & Chr(34) & "," + IIf(Val(dtBOM.Rows(iLoop).Item("OrderedQty")) > Val(dtBOM.Rows(iLoop).Item("ReceivedQty")), "1", "2") + ")"
                If dtBOM.Rows(iLoop).Item("ReceivedQty") > 0 Then Response.Write("<a class='questions' href='" & strVal & "'>")
                Response.Write(Trim(IIf(dtBOM.Rows(iLoop).Item("ReceivedQty") > dtBOM.Rows(iLoop).Item("OrderedQty"), dtBOM.Rows(iLoop).Item("OrderedQty"), dtBOM.Rows(iLoop).Item("ReceivedQty"))))
                Response.Write("</a></td>")

                ' Stock In
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(IIf(dtBOM.Rows(iLoop).Item("StockIn") > dtBOM.Rows(iLoop).Item("OrderedQty"), dtBOM.Rows(iLoop).Item("OrderedQty"), dtBOM.Rows(iLoop).Item("StockIn"))))
                Response.Write("</td>")

                ' Stock Out
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("StockOut")))
                Response.Write("</td>")

                ' Returned Qty
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("ReturnedQty")))
                Response.Write("</td>")

                ' Issue Bal
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("IssueBal")))
                Response.Write("</td>")

                ' Material Type
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                Response.Write(Trim(dtBOM.Rows(iLoop).Item("Mat_TypeDs")))
                Response.Write("</td>")

                Response.Write("</tr>")

            Next
            Response.Write("<tr style='height:30px;' >")
            Response.Write("<td nowrap colspan=13  align='Left' valign='middle' class=' Bold  questext2   BorderTopSilver'>&nbsp; &nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub

        Private Sub PrintProductionDetails()
            If dtProduction Is Nothing OrElse dtProduction.Rows.Count < 1 Then Exit Sub
            Dim drOut, drIn As DataRow()
            Dim strVal As String

            Response.Write("<table cellspacing='0' cellpadding='1' style='margin-top:30px;' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr style='height:30px;' >")
            Response.Write("<td nowrap width='10%' colspan=7  align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderTopSilver'>&nbsp;PRODUCTION DETAILS&nbsp;</td>")
            Response.Write("</tr>")
            For i = 0 To dtProduction.Rows.Count - 1
                Response.Write("<tr style='height:25px;'>")
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class=' Bold  questext2 BorderLeft  BorderTopSilver'>&nbsp;Job Order No.&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' class=' Bold  questext2  BorderTopSilver'>&nbsp;")
                strAnchorVPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & "," & Chr(34) & "302046000" & Chr(34) & "," & Chr(34) & "31" & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & Chr(34) & "36" & Chr(34) & "," & Chr(34) & Trim(dtProduction.Rows(i).Item("VHDR_RowID")) & Chr(34) & ")"
                Response.Write("<a class='AncHomePage' href='" & strAnchorVPOEntry & "'>" & Trim(dtProduction.Rows(i).Item("IIVPONO")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td nowrap align='right' valign='middle' class=' Bold  questext2  BorderTopSilver'>&nbsp;Order Date:&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap colspan=4 align='left' valign='middle' class=' questext2 BorderRightSilver BorderTopSilver'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtProduction.Rows(i).Item("VPODate")) & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr style='height:20px;'>")
                Response.Write("<td nowrap width='10%' rowspan=2 align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Activity&nbsp;</td>")
                Response.Write("<td nowrap width='10%' colspan=3 align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver  BorderTopSilver'>&nbsp;Input Detail&nbsp;</td>")
                Response.Write("<td nowrap width='10%' colspan=3 align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver  BorderTopSilver'>&nbsp;Output Detail&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr >")
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Particulars&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Programmed Qty.&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Issued Qty.&nbsp;</td>")
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderBottomSilver BorderRightSilver  BorderTopSilver'>&nbsp;Particulars&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Programmed Qty.&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Received Qty.&nbsp;</td>")
                Response.Write("</tr>")
                ' ------------------------------------------------------------------------------------------


                ' ---------------- Details -----------------------------------------------------------------
                drIn = dtInputOutput.Select("VHDR_RowID ='" & Trim(dtProduction.Rows(i).Item("VHDR_RowID")) & "'")
                drOUt = dtInputOutput.Select("O_VHDRID ='" & Trim(dtProduction.Rows(i).Item("VHDR_RowID")) & "'")

                For iLoop = 0 To Math.Max(drIn.Length, drOUt.Length) - 1

                    Response.Write("<tr style='height:22px;'>")

                    ' Activity
                    Response.Write("<td nowrap align='center' valign='middle' class='Bold BorderRight " & IIf(iLoop = 0, "BorderTop", "") & " questext2'>&nbsp;")
                    If iLoop = 0 Then Response.Write(Trim(dtProduction.Rows(i).Item("ComponentDs")))
                    Response.Write("&nbsp;</td>")

                    ' Input Particulars
                    Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    'Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "MATERIALENT" & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("ItemTypeID")) & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("CategoryID")) & Chr(34) & "," & Chr(34) & Trim(dtBOM.Rows(iLoop).Item("MaterialID")) & Chr(34) & ")'> " & Trim(dtInputOutput.Rows(iLoop).Item("Mat_Ds")) & "</a>")
                    If drIn.Length > iLoop Then Response.Write(Trim(drIn(iLoop).Item("Inp_MatDs")))
                    Response.Write("&nbsp;</td>")

                    ' Input Programmed Qty
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    If drIn.Length > iLoop Then Response.Write(Trim(drIn(iLoop).Item("Inp_ProgrammedQty")))
                    Response.Write("&nbsp;</td>")

                    ' Input Issued Qty
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;")
                    If drIn.Length > iLoop Then
                        strVal = "javascript:jsCallMasterForm(" & Chr(34) & "STOCKNAV" & Chr(34) & "," & Chr(34) & IIf(Val(drIn(iLoop).Item("NumVal")) = 0, "302022000", "302021000") & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & "" + Trim(drIn(iLoop).Item("VPOInputpRowID")) + "" & Chr(34) & "," & IIf(Val(drIn(iLoop).Item("NumVal")) = 0, "0", "1") & "," & Chr(34) & "24" & Chr(34) & "," + IIf(Val(drIn(iLoop).Item("Inp_ProgrammedQty")) > Val(drIn(iLoop).Item("Inp_IssuedQty")), "1", "2") + ")"
                    End If
                    If drIn.Length > iLoop AndAlso drIn(iLoop).Item("Inp_IssuedQty") > 0 Then Response.Write("<a class='questions' href='" & strVal & "'>")
                    If drIn.Length > iLoop Then Response.Write(Trim(drIn(iLoop).Item("Inp_IssuedQty")))
                    Response.Write("</a>&nbsp;</td>")

                    ' Output Particulars
                    Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    If drOut.Length > iLoop Then Response.Write(Trim(drOut(iLoop).Item("Out_MatDs")))
                    Response.Write("&nbsp;</td>")

                    ' Output Programmed Qty
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    If drOut.Length > iLoop Then Response.Write(Trim(drOut(iLoop).Item("Out_ProgrammedQty")))
                    Response.Write("&nbsp;</td>")

                    ' Received Qty
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;")
                    If drOut.Length > iLoop Then
                        strVal = "javascript:jsCallMasterForm(" & Chr(34) & "STOCKNAV" & Chr(34) & "," & Chr(34) & "302021000" & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & "" + Trim(drOut(iLoop).Item("VPOOutputpRowID")) + "" & Chr(34) & ",1," & Chr(34) & "14" & Chr(34) & "," + IIf(Val(drOut(iLoop).Item("Out_ProgrammedQty")) > Val(drOut(iLoop).Item("Out_AcceptedQty")), "1", "2") + ")"
                    End If
                    If drOut.Length > iLoop AndAlso drOut(iLoop).Item("Out_AcceptedQty") > 0 Then Response.Write("<a class='questions' href='" & strVal & "'> ")
                    If drOut.Length > iLoop Then Response.Write(Trim(drOut(iLoop).Item("Out_AcceptedQty")))
                    Response.Write("</a>&nbsp;</td>")

                    Response.Write("</tr>")

                Next
            Next
            Response.Write("<tr style='height:30px;' >")
            Response.Write("<td nowrap colspan=7  align='Left' valign='middle' class=' Bold  questext2  BorderTopSilver'>&nbsp; &nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub

        Private Sub PrintProcessDetails()
            If dtProcess Is Nothing OrElse dtProcess.Rows.Count < 1 Then Exit Sub

            Dim dr() As DataRow
            Dim dtTemp As DataTable
            Dim strVal As String

            dtTemp = dtProcess.DefaultView.ToTable(True, "VHDR_RowID", "IIVPONO", "VPODate")
            Response.Write("<table cellspacing='0' cellpadding='1' style='margin-top:30px;' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr style='height:30px;' >")
            Response.Write("<td nowrap width='10%' colspan=11  align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderTopSilver'>&nbsp;PROCESS DETAILS&nbsp;</td>")
            Response.Write("</tr>")
            For i = 0 To dtTemp.Rows.Count - 1
                Response.Write("<tr style='height:25px;'>")
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class=' Bold  questext2 BorderLeft  BorderTopSilver'>&nbsp;Process Order No.&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap align='left' valign='middle' class=' Bold  questext2  BorderTopSilver'>&nbsp;")
                strAnchorVPOEntry = "javascript:jsCallMasterForm(" & Chr(34) & "VPO_ENT" & Chr(34) & "," & Chr(34) & "302044000" & Chr(34) & "," & Chr(34) & "11" & Chr(34) & "," & Chr(34) & "2" & Chr(34) & "," & Chr(34) & "34" & Chr(34) & "," & Chr(34) & Trim(dtTemp.Rows(i).Item("VHDR_RowID")) & Chr(34) & ")"
                Response.Write("<a class='AncHomePage' href='" & strAnchorVPOEntry & "'>" & Trim(dtTemp.Rows(i).Item("IIVPONO")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td nowrap align='right' valign='middle' class=' Bold  questext2  BorderTopSilver'>&nbsp;Order Date:&nbsp;&nbsp;</td>")
                Response.Write("<td nowrap colspan=8 align='left' valign='middle' class=' questext2 BorderRightSilver BorderTopSilver'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtTemp.Rows(i).Item("VPODate")) & "&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr style='height:20px;'>")
                Response.Write("<td nowrap width='10%' rowspan=2 align='Left' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Process&nbsp;</td>")
                Response.Write("<td nowrap width='10%' colspan=4 align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver  BorderTopSilver'>&nbsp;Material Detail&nbsp;</td>")
                Response.Write("<td nowrap width='10%' colspan=6 align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver  BorderTopSilver'>&nbsp;Quantity Detail&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr >")
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Particulars&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Color&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Width&nbsp;</td>")
                Response.Write("<td nowrap width='10%' align='center' valign='middle' class=' Bold silver questext2 BorderLeft BorderBottomSilver BorderRightSilver  BorderTopSilver'>&nbsp;Unit&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Programmed&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Ordered&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Received&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Accepted&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Rejected&nbsp;</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' Bold silver questext2 BorderRightSilver BorderBottomSilver BorderTopSilver'>&nbsp;Balance&nbsp;</td>")
                Response.Write("</tr>")
                ' ------------------------------------------------------------------------------------------


                ' ---------------- Details -----------------------------------------------------------------
                dr = dtProcess.Select("VHDR_RowID ='" & Trim(dtTemp.Rows(i).Item("VHDR_RowID")) & "'")

                For iLoop = 0 To dr.Length - 1

                    Response.Write("<tr style='height:22px;'>")

                    ' Process
                    Response.Write("<td nowrap align='center' valign='middle' class='Bold BorderRight " & IIf(iLoop = 0, "BorderTop", "") & " questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("Process")))
                    Response.Write("&nbsp;</td>")

                    ' Particulars
                    Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write("<a class='questions' href='javascript:jsCallMasterForm(" & Chr(34) & "MATERIALENT" & Chr(34) & "," & Chr(34) & Trim(dr(iLoop).Item("ItemTypeID")) & Chr(34) & "," & Chr(34) & Trim(dr(iLoop).Item("CategoryID")) & Chr(34) & "," & Chr(34) & Trim(dr(iLoop).Item("MaterialID")) & Chr(34) & ")'> " & Trim(dr(iLoop).Item("Mat_Ds")) & "</a>")
                    'Response.Write(Trim(dr(iLoop).Item("Mat_Ds")))
                    Response.Write("&nbsp;</td>")

                    ' Color
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("ColorDs")))
                    Response.Write("&nbsp;</td>")

                    ' Width
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("Width")))
                    Response.Write("&nbsp;</td>")

                    ' Unit
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("UnitDs")))
                    Response.Write("&nbsp;</td>")

                    ' Programmed 
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("ProgrammedQty")))
                    Response.Write("&nbsp;</td>")

                    ' Ordered
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("OrderQty")))
                    Response.Write("&nbsp;</td>")

                    ' Received
                    Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    strVal = "javascript:jsCallMasterForm(" & Chr(34) & "STOCKNAV" & Chr(34) & "," & Chr(34) & "302022000" & Chr(34) & "," & Chr(34) & "" + Trim(dr(iLoop).Item("VPOItemDtlID")) + "" & Chr(34) & "," & Chr(34) & Chr(34) & ",0," & Chr(34) & "13" & Chr(34) & "," + IIf(Val(dr(iLoop).Item("OrderQty")) > Val(dr(iLoop).Item("ReceivedQty")), "1", "2") + ")"
                    Response.Write("<a class='questions' href='" & strVal & "'> " & Trim(dr(iLoop).Item("ReceivedQty")) & "</a>")
                    Response.Write("&nbsp;</td>")

                    ' Accepted 
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("AcceptedQty")))
                    Response.Write("&nbsp;</td>")

                    ' Rejected
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;")
                    Response.Write(Trim(dr(iLoop).Item("RejectedQty")))
                    Response.Write("&nbsp;</td>")

                    ' Balance
                    Response.Write("<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;")
                    Response.Write(dr(iLoop).Item("OrderQty") - dr(iLoop).Item("AcceptedQty"))
                    Response.Write("&nbsp;</td>")

                    Response.Write("</tr>")

                Next
            Next
            Response.Write("<tr style='height:30px;' >")
            Response.Write("<td nowrap colspan=11  align='Left' valign='middle' class=' Bold  questext2  BorderTopSilver'>&nbsp; &nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.GeneralOrderTracking,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('GENERALORDERTRACKING', GeneralOrderTracking, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
