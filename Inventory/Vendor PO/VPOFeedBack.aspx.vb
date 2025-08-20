
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class VPOFeedBack
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtModLog, dtFormConfig, dtMRPRef_JWO, dtMRPRef_I_JWO, dtMRPRef_O_JWO, dtStockMenu, dtCostSheet As DataTable
        Public strVPOTypeID, strIIVPONo As String
        Public strOptionID, strRemoveStatus, strQry, strCommunityID, strCaptionConfigPrefix, strAuditLog As String

        Public dtVPO_Hdr, dtVPO_VPOList, dtFeedBack_Hdr, dtFeedBack_Inp, dtFeedBack_Out As DataTable
        Public strPOItemDtlpRowID, strPActivityID, strVPOCaptionMainID, strVPOTypeDescr As String
        Public strVPOpRowID, strVPOMRPRefID, strMRPCostSheetID, strVPO_PORefID, strPageHeading As String
        Public iMode, iWorkType, intTotalPages, intSelectedPage, intPageSize, intCloseMe, intDtFormat As Integer
       
        Public blnRefresh As Boolean
        Public blnShowCommercialInfo, blnShowCustomer, IsVPOApprovalEnabled, BlnEdit, BlnAdd, BlnView, BlnDelete As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

#Region "VPO FeedBack Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(VPOFeedBack))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            strCommunityID = Trim(Request("CommunityID"))

            'VPO Detail MainID And Caption By Deepak
            strVPOpRowID = ""
            strOptionID = Trim(Request("OptionID"))
            strVPOCaptionMainID = "38"
            iMode = Val(Request("imode"))
            strPageHeading = "Production Feedback"
            strVPOpRowID = Trim(Request("VPOpRowID"))
            strMRPCostSheetID = Trim(Request("MRPCostSheetID"))
            strPOItemDtlpRowID = Trim(Request("POItemRowID"))
            strPActivityID = Trim(Request("PActivityID"))
            'VPO Detail MainID And Caption By Deepak

           


            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")


            BlnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") 'ADD
            BlnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            BlnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") 'View
            BlnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") 'Delete


            IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strVPOCaptionMainID & "~08")) > 0

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")


           
            If Not LoadDataTables(strVPOpRowID) Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))


            dtStockMenu = CommonFxn.LoadStockTransTypes(CommonFxn.User.ID, "Substring(opt.OptionID,8,2) in (26,31,76)")




            If CommonFxn.CheckUserState(Request.RawUrl, Trim("302022000")) Then

            End If

            ErrorCode2Msg()
            strVPOTypeDescr = strPageHeading
            Me.Title = strPageHeading

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender

            dtFormConfig = FrontObject.GetFormConfig("VPOFEEDBACK")

            ' ----- Load Documents Menu ----------------------------------------
            BuildDocMenu()
            ' ------------------------------------------------------------------

            ' ----- Build Client Side Script -----------------------------------
            BuildClientSideScript()
            ' ------------------------------------------------------------------
        End Sub

#End Region

#Region "Ajax Method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function VPODateHTML(ByVal i As Integer, ByVal sDate As String, ByVal sProwID As String) As String
            Dim sHTML As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            sHTML = FrontObject.GetC1DateTextHTML("txtFeedBackDate_" & i & "", "hdFeedBackDate_" & i & "", sDate, , sProwID.Length < 2, False)
            Return sHTML
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function VPOInputMaterial(ByVal strVPO_pRowID As String, ByVal strMRPCS_pRowID As String) As String
            Dim sHTML, sQuery As String
            Dim dsAjax As DataSet
            sQuery = "Select Inp.pRowID As MRPInputMaterialID,Isnull(Inp.MaterialID,'') As MaterialID,Isnull(Inp.Quantity,0) As Qty, "
            sQuery &= "Inp.numval1, Isnull(Mat.ItemDescr,'') As MaterialName,Isnull(Mat.PurchUnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName "
            sQuery &= "from POMRPInputMaterial Inp "
            sQuery &= "Left Join vwMaterialMst Mat on Mat.pRowID=Inp.MaterialID "
            sQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.PurchUnitID And CUnit.GenID='050' "
            sQuery &= "Where Inp.numval1=0 And Inp.POMRPCostSheetID='" & strMRPCS_pRowID & "' "
            sQuery &= " Union "
            sQuery &= "Select Inp.pRowID As MRPInputMaterialID,Isnull(Inp.MaterialID,'') As MaterialID,Isnull(Inp.Quantity,0) As Qty,Inp.numval1,Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As MaterialName,Isnull(Mat.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName  "
            sQuery &= "from POMRPInputMaterial Inp "
            sQuery &= "Left Join ItemMst Mat on Mat.pRowID=Inp.MaterialID "
            sQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.UnitID And CUnit.GenID='050' "
            sQuery &= "Where Inp.numval1=1 And Inp.POMRPCostSheetID='" & strMRPCS_pRowID & "' "
         
            'sQuery = "Select Inp.pRowID,MRPRef.pRowID As VPOMRPRefID,Inp.MRPInputMaterialID,Isnull(Inp.MaterialID,'') As MaterialID,Isnull(Inp.Qty,0) As Qty,Inp.numval1, "
            'sQuery &= "Isnull(Mat.ItemDescr,'') As MaterialName,Isnull(Mat.PurchUnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName "
            'sQuery &= "from VPOInputMaterialDtl Inp "
            'sQuery &= "Inner Join VPOMRPRef MRPRef on MRPRef.pRowID=Inp.VPOMRPRefID "
            'sQuery &= "Left Join vwMaterialMst Mat on Mat.pRowID=Inp.MaterialID "
            'sQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.PurchUnitID And CUnit.GenID='050' "
            'sQuery &= " Where Inp.numval1=0 And MRPRef.VPOHdrID='" & strVPO_pRowID & "'  "
            'sQuery &= " And MRPRef.MRPCostSheetID='" & strMRPCS_pRowID & "' "
            'sQuery &= " Union "
            'sQuery &= "Select Inp.pRowID,MRPRef.pRowID As VPOMRPRefID,Inp.MRPInputMaterialID,Isnull(Inp.MaterialID,'') As MaterialID,Isnull(Inp.Qty,0) As Qty,Inp.numval1, "
            'sQuery &= "Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As MaterialName,Isnull(Mat.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName "
            'sQuery &= "from VPOInputMaterialDtl Inp "
            'sQuery &= "Inner Join VPOMRPRef MRPRef on MRPRef.pRowID=Inp.VPOMRPRefID "
            'sQuery &= "Left Join ItemMst Mat on Mat.pRowID=Inp.MaterialID "
            'sQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.UnitID And CUnit.GenID='050' "
            'sQuery &= " Where Inp.numval1=1 And MRPRef.VPOHdrID='" & strVPO_pRowID & "'  "
            'sQuery &= "And MRPRef.MRPCostSheetID='" & strMRPCS_pRowID & "' "

           

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            dsAjax = CommonFxn.GetData(sQuery)
            If IsNothing(dsAjax) Then Return ""
            sHTML = ""

            If dsAjax.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsAjax.Tables(0).Rows.Count - 1
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("MRPInputMaterialID")) & "~" '0 Index MRP Input pRowID
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("MaterialID")) & "~" '1 Index
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("MaterialName")) & "~" '2 Index
                    sHTML &= "0~" '3 Index
                    sHTML &= "" & Val(dsAjax.Tables(0).Rows(i).Item("Qty")) & "~" '4 Index
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("CUnitID")) & "~" '5 Index
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("CUnitName")) & "~" '6 Index
                    sHTML &= "" & Val(dsAjax.Tables(0).Rows(i).Item("numVal1")) & "~" '7 Index
                    If i < dsAjax.Tables(0).Rows.Count - 1 Then sHTML &= "|"
                Next
            End If

          


            Return sHTML
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function VPOOutputMaterial(ByVal strVPO_pRowID As String, ByVal strMRPCS_pRowID As String) As String
            Dim sHTML, sQuery As String
            Dim dsAjax As DataSet
            sQuery = "Select Outp.pRowID As MRPOutputMaterialID,Isnull(Outp.MaterialID,'') As MaterialID,Isnull(Outp.Quantity,0) As Qty, "
            sQuery &= "Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IntroCode, "
            sQuery &= "Isnull(Mat.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName,Isnull(Outp.AddOnInfo,'') As AddOnInfo "
            sQuery &= "from POMRPOutputMaterial Outp "
            sQuery &= "Left Join ItemMst Mat on Mat.pRowID=Outp.MaterialID "
            sQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.UnitID And CUnit.GenID='050' "
            sQuery &= "Where Outp.POMRPCostSheetID='" & strMRPCS_pRowID & "' "
         
            'sQuery &= "Select Outp.pRowID,MRPRef.pRowID As VPOMRPRefID,Outp.MRPOutputMaterialID,Isnull(Outp.MaterialID,'') As MaterialID, "
            'sQuery &= "Isnull(Outp.Qty,0) As Qty,Outp.numval1, Isnull(Mat.ItemDescr,'') As MaterialName, Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As IntroCode,Isnull(Mat.UnitID,'') As CUnitID, "
            'sQuery &= "Isnull(CUnit.MainDescr,'') As CUnitName,Isnull(Outp.AddOnInfo,'') As AddOnInfo from VPOOutputMaterialDtl Outp  "
            'sQuery &= "Inner Join VPOMRPRef MRPRef on MRPRef.pRowID=Outp.VPOMRPRefID "
            'sQuery &= "Left Join ItemMst Mat on Mat.pRowID=Outp.MaterialID "
            'sQuery &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.UnitID And CUnit.GenID='050' "
            'sQuery &= "Where MRPRef.VPOHdrID='" & strVPO_pRowID & "'  And MRPRef.MRPCostSheetID='" & strMRPCS_pRowID & "' "

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            dsAjax = CommonFxn.GetData(sQuery)
            If IsNothing(dsAjax) Then Return ""
            sHTML = ""

            If dsAjax.Tables(0).Rows.Count > 0 Then
                For i = 0 To dsAjax.Tables(0).Rows.Count - 1
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("MRPOutputMaterialID")) & "~" '0 Index MRP Input pRowID
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("MaterialID")) & "~" '1 Index
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("IntroCode")) & "~" '2 Index
                    sHTML &= "0~" '3 Index
                    sHTML &= "" & Val(dsAjax.Tables(0).Rows(i).Item("Qty")) & "~" '4 Index
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("CUnitID")) & "~" '5 Index
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("CUnitName")) & "~" '6 Index
                    sHTML &= "" & Trim(dsAjax.Tables(0).Rows(i).Item("AddOnInfo")) & "~" '7 Index
                    If i < dsAjax.Tables(0).Rows.Count - 1 Then sHTML &= "|"
                Next
            End If


            Return sHTML
        End Function
#End Region

#Region " Load Data "
        Private Function LoadDataTables(ByVal pRowID As String) As Boolean
            If pRowID = "" Then Return False
            strQry = "Select VPo.pRowID,VPO.VPOTypeID,VPO.IIVPONo,VPO.VPODate,VPO.Status,Isnull(VPo.CancelID,'') As CancelID,Isnull(VPo.CancelReason,'') As CancelReason,VPO.CompanyID,VPO.VendorID,VPo.DelvDate,Isnull(VPo.DelvPlace,'') As DelvPlaceID,Isnull(VPO.PActivity,'') As PActivityID,Isnull(VPO.ItemID,'') As ItemID, "
            strQry &= "Isnull(Comp.DisplayName,'') As CompanyName,Isnull(Ven.MainDescr,'') As VendorName,Isnull(DPlace.MainDescr,'') As DelvPlaceName,Isnull(Activity.MainDescr,'') As PActivityName,Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),'') As ItemName,Isnull(LTRIM(RTRIM(Style.ItemDescr)),'') As ItemDescr "
            strQry &= "from VPOHdr VPO  "
            strQry &= "Left Join AssoHeader Comp on Comp.pRowID=VPO.CompanyID And Comp.AssoType='91' "
            strQry &= "Left JOIN GenMst Ven On Ven.pGenRowID = VPO.VendorID And Ven.GenID='445' And numVal3=1 "
            strQry &= "Left Join GenMst DPlace On DPlace.pGenRowID = VPo.DelvPlace And DPlace.GenID='445' "
            strQry &= "Left Join GenMst Activity On Activity.pGenRowID = Isnull(VPo.PActivity,'') And Activity.numVal3=3 And Activity.GenID='045' "
            strQry &= "Left Join ItemMst Style on Style.pRowID=VPo.ItemID "
            strQry &= "Where VPo.pRowID = '" & strVPOpRowID & "' And VPo.recEnable=1 "
            'strMRPCostSheetID

            strQry &= "          " & Chr(253) & "            "
            strQry &= "Select Isnull(MRP.pRowID,'') As MRP_RowID,Isnull(MRP.Status,0) As Status from POMRPCostsheet CS "
            strQry &= "Left Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID "
            strQry &= "Where CS.ComponentType=2  "
            strQry &= "And CS.pRowID='" & strMRPCostSheetID & "' "


            strQry &= "          " & Chr(253) & "            "
            strQry &= " Select Feed.pRowID,Feed.FeedBackDate,Feed.AddOnInfo,'' As Input,'' As Output "
            strQry &= "from VPOFeedBackHdr Feed "
            strQry &= "Where Feed.VPOHdrID = '" & strVPOpRowID & "' And Feed.recEnable=1 And Feed.MRPCostSheetID='" & strMRPCostSheetID & "' "

            strQry &= "          " & Chr(253) & "            "

            strQry &= " Select FInp.pRowID,FHdr.pRowID As FeedBackHdrID,FInp.MRPInputDataKeyID,Isnull(FInp.QTy,0) As EnterQty,Isnull(MRP_ID.Quantity,0) As MaxQty,MRP_ID.MaterialID,Isnull(Mat.ItemDescr,'') As ItemName,MRP_ID.numval1, "
            strQry &= " Isnull(Mat.PurchUnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName "
            strQry &= " from VPOFeedBackInp FInp "
            strQry &= " Left Join VPOFeedBackHdr FHdr on FHdr.pRowID=FInp.VPOFeedBackHdrID "
            strQry &= "Left Join POMRPInputMaterial MRP_ID on MRP_ID.pRowID=FInp.MRPInputDataKeyID "
            strQry &= "Left Join vwMaterialMst Mat on Mat.pRowID=MRP_ID.MaterialID "
            strQry &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.PurchUnitID And CUnit.GenID='050' "
            strQry &= "Where FHdr.MRPCostSheetID='" & strMRPCostSheetID & "' And MRP_ID.Numval1=0 "
            strQry &= " Union "
            strQry &= " Select FInp.pRowID,FHdr.pRowID As FeedBackHdrID,FInp.MRPInputDataKeyID,Isnull(FInp.QTy,0) As EnterQty,Isnull(MRP_ID.Quantity,0) As MaxQty,MRP_ID.MaterialID,Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As ItemName,MRP_ID.numval1, "
            strQry &= " Isnull(Mat.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName  "
            strQry &= "from VPOFeedBackInp FInp "
            strQry &= " Left Join VPOFeedBackHdr FHdr on FHdr.pRowID=FInp.VPOFeedBackHdrID "
            strQry &= " Left Join POMRPInputMaterial MRP_ID on MRP_ID.pRowID=FInp.MRPInputDataKeyID "
            strQry &= "Left Join ItemMst Mat on Mat.pRowID=MRP_ID.MaterialID "
            strQry &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.UnitID And CUnit.GenID='050' "
            strQry &= "Where FHdr.MRPCostSheetID='" & strMRPCostSheetID & "' And MRP_ID.Numval1=1 "

            strQry &= "          " & Chr(253) & "            "

            strQry &= "Select FOut.pRowID,FHdr.pRowID As FeedBackHdrID,FOut.MRPOutputDataKeyID,Isnull(FOut.QTy,0) As EnterQty,Isnull(MRP_ID.Quantity,0) As MaxQty,MRP_ID.MaterialID,Isnull(Left(Mat.ItemNo,2) + Convert(varchar,Convert(int,Substring(Mat.ItemNo,3,8))),'') As ItemName, "
            strQry &= "Isnull(Mat.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName,Isnull(MRP_ID.AddOnInfo,'') As  AddOnInfo  "
            strQry &= "from VPOFeedBackOut FOut "
            strQry &= "Left Join VPOFeedBackHdr FHdr on FHdr.pRowID=FOut.VPOFeedBackHdrID "
            strQry &= "Left Join POMRPOutputMaterial MRP_ID on MRP_ID.pRowID=FOut.MRPOutputDataKeyID "
            strQry &= "Left Join ItemMst Mat on Mat.pRowID=MRP_ID.MaterialID "
            strQry &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.UnitID And CUnit.GenID='050' "
            strQry &= "Where FHdr.MRPCostSheetID='" & strMRPCostSheetID & "'  "


            DataSet = CommonFxn.GetData(strQry)

            If IsNothing(DataSet) Then Return False
            If DataSet.Tables.Count < 5 Then Return False
            If DataSet.Tables(0).Rows.Count < 1 Then Return False

            dtVPO_Hdr = DataSet.Tables(0) 'VPO Header Detail

            dtCostSheet = DataSet.Tables(1) 'CostSheet Detail

            dtFeedBack_Hdr = DataSet.Tables(2) 'FeedBack Detail

            If DataSet.Tables(2).Rows.Count > 0 Then
                iMode = 2
            Else
                iMode = 1
            End If



            dtFeedBack_Inp = DataSet.Tables(3) 'Input Material
            dtFeedBack_Out = DataSet.Tables(4) 'Output Material

            Return True
        End Function

        Private Function LoadDataSearch(ByVal pRowID As String) As Boolean
            strQry = "Select VPO.pRowID As VPOHdrID,Isnull(Ref.MRPCOSTSheetID,'') As MRPCOSTSheetID,VPO.IIVPONo,Isnull(Ven.MainDescr,'') As Vendor,Isnull(Co.DisplayName,'') As Company, "
            strQry &= "Isnull(Activity.MainDescr,'') As PActivityName,Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),'') As ItemCode,Isnull(LTRIM(RTRIM(Style.ItemDescr)),'') As ItemDescr "
            strQry &= "from VPOMRPRef Ref "
            strQry &= "Left Join VPOHdr VPO on VPO.pRowID=Ref.VPOHdrID "
            strQry &= "Left JOIN AssoHeader Co On Co.pRowID = VPO.CompanyID "
            strQry &= "Left Join GenMst Activity on Activity.pGenRowID=VPO.PActivity And Activity.GenID = '045' And Activity.numVal3 = 3 "
            strQry &= "Left JOIN GenMst Ven On Ven.pGenRowID = VPO.VendorID And Ven.GenID='445' And Ven.numVal3=1 "
            strQry &= "Left Join ItemMst Style on Style.pRowID=VPO.ItemID "
            strQry &= "Where VPO.VPOTypeID='36'  "
            'Search Internal Work Order
            strQry &= "And  Ref.MRPCOSTSheetID In ("
            strQry &= "Select MRPCs.pRowID As MRPCSpRowID from POMRPCostSheet MRPCs "
            strQry &= "Left Join POMRP MRPHdr on MRPHdr.pRowID=MRPCs.POMRPHdrID "
            strQry &= "Left Join POItemDTl POIDtl on POIDtl.pRowID=MRPHdr.POItemDtlID "
            strQry &= "Left Join POItemHdr POIHdr on POIHdr.pRowID=POIDtl.POItemHdrID "
            strQry &= "Where MRPCs.ComponentType=2 And POIHdr.pRowID='" & strPOItemDtlpRowID & "' And MRPCs.ComponentID='" & strPActivityID & "' "
            strQry &= " )"
            'Search Internal Work Order
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Return False
            dtVPO_VPOList = DataSet.Tables(0)
            Return True
        End Function

        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem
            mnuPOOptions.Items.Clear()
            c1MenuItem = FrontObject.CreateC1MenuItem(0, "" & IIf(iMode = 1, "Save", "Update") & "", "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\..\sysImages\icon_Save.gif")
            mnuPOOptions.Items.Add(c1MenuItem)
            mnuPOOptions.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

#End Region

#Region "Insert Update FeedBack "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            If Not Save_FeedBack_Insert() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If



            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadDataTables(strVPOpRowID)
            BuildDocMenu()
            blnRefresh = True
        End Sub

        Private Function Save_FeedBack_Insert() As Boolean
            Dim strFeedBackData, strFeedBackpRowID, strFeedBackpRowID_New, strQuery As String
            Dim FeedBack_Main(), FeedBack_Sub(), Inp_RowData, Out_RowData As String
            strQuery = ""

            strFeedBackData = Trim(Request("hdInsertUpdateFeedBack"))

            'First Split
            FeedBack_Main = Split(strFeedBackData, "|")
            'First Split
            For i = 0 To FeedBack_Main.Length - 1
                strFeedBackpRowID = ""

                FeedBack_Sub = Split(FeedBack_Main(i), "~")

                If FeedBack_Sub.Length = 6 Then 'Length Condition Start
                    Inp_RowData = "" : Out_RowData = ""
                    Inp_RowData = FeedBack_Sub(3)
                    Out_RowData = FeedBack_Sub(4)

                    strFeedBackpRowID = FeedBack_Sub(0)

                    If strFeedBackpRowID = "N" And FeedBack_Sub(5) Then
                        strFeedBackpRowID_New = CommonFxn.GenerateNewID("VPOFeedBackHdr")
                        strQuery = "Insert Into VPOFeedBackHdr(pRowID,LocID,VPOHdrID,MRPCostSheetID,FeedBackDate,AddOnInfo,recEnable,recDirty,recAddUser,recAddDt,recUser,recDt)Values"
                        strQuery &= "('" & strFeedBackpRowID_New & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strVPOpRowID & "','" & strMRPCostSheetID & "',"
                        strQuery &= "" & CommonFxn.DateCheck.GetStr2DateToSave(FeedBack_Sub(1)) & ","
                        strQuery &= "'" & Trim(FeedBack_Sub(2)) & "',"
                        strQuery &= "1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',GetDate()"
                        strQuery &= ")"

                        If CommonFxn.ExecuteQuery(strQuery, strFeedBackpRowID_New, "Insertion", "VPOFeedBackHdr") < 0 Then
                            ErrorCode2Msg("Could not Insert FeedBack!")
                            Return False
                        End If

                        If Not Insert_Update_InputData(strFeedBackpRowID_New, Inp_RowData) Then
                            ErrorCode2Msg("Could not Insert FeedBack Input Data!")
                            Return False
                        End If

                        If Not Insert_Update_OutputData(strFeedBackpRowID_New, Out_RowData) Then
                            ErrorCode2Msg("Could not Insert FeedBack Output Data!")
                            Return False
                        End If



                    ElseIf strFeedBackpRowID <> "" Then

                        strQuery = "Select pRowID From VPOFeedBackHdr " & _
                        " Where pRowID = '" & strFeedBackpRowID & "' "
                        DataSet = CommonFxn.GetData(strQuery)

                        If IsNothing(DataSet) Then Return False
                       


                    If FeedBack_Sub(5) Then
                        strQuery = "Update VPOFeedBackHdr Set " & _
                               " FeedBackDate = " & CommonFxn.DateCheck.GetStr2DateToSave(FeedBack_Sub(1)) & ", " & _
                               " AddOnInfo = '" & Trim(FeedBack_Sub(2)) & "', " & _
                                       " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                                       " Where pRowID = '" & strFeedBackpRowID & "'"
                        If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                            ErrorCode2Msg("Could not update FeedBack!")
                            Return False
                        End If

                            If Not Insert_Update_InputData(strFeedBackpRowID, Inp_RowData) Then
                                ErrorCode2Msg("Could not update FeedBack Input Data!")
                                Return False
                            End If


                            If Not Insert_Update_OutputData(strFeedBackpRowID, Out_RowData) Then
                                ErrorCode2Msg("Could not Insert FeedBack Output Data!")
                                Return False
                            End If


                        Else

                           
                            'Output Data Delete
                            strQuery = "Select pRowID From VPOFeedBackOut " & _
                           " Where VPOFeedBackHdrID = '" & strFeedBackpRowID & "' "
                            DataSet = CommonFxn.GetData(strQuery)
                            If IsNothing(DataSet) Then Return False

                            If DataSet.Tables(0).Rows.Count > 0 Then
                                strQuery = "Delete VPOFeedBackOut " & _
                                " Where VPOFeedBackHdrID = '" & strFeedBackpRowID & "'"
                                If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                                    ErrorCode2Msg("Could not delete FeedBack Output Data!")
                                    Return False
                                End If
                            End If
                            'Output Data Delete

                            'Input Data Delete
                            strQuery = "Select pRowID From VPOFeedBackInp " & _
                           " Where VPOFeedBackHdrID = '" & strFeedBackpRowID & "' "
                            DataSet = CommonFxn.GetData(strQuery)
                            If IsNothing(DataSet) Then Return False

                            If DataSet.Tables(0).Rows.Count > 0 Then
                                strQuery = "Delete VPOFeedBackInp " & _
                                " Where VPOFeedBackHdrID = '" & strFeedBackpRowID & "'"
                                If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                                    ErrorCode2Msg("Could not delete FeedBack Input Data!")
                                    Return False
                                End If
                            End If
                            'Input Data Delete


                            

                            strQuery = "Delete VPOFeedBackHdr " & _
                             " Where pRowID = '" & strFeedBackpRowID & "'"


                            If CommonFxn.ExecuteQuery(strQuery) < 0 Then
                                ErrorCode2Msg("Could not delete FeedBack!")
                                Return False
                            End If

                            'If Not Insert_Update_InputData(strFeedBackpRowID, Inp_RowData, 1) Then
                            '    ErrorCode2Msg("Could not delete FeedBack Input Data!")
                            '    Return False
                            'End If

                        End If



                    End If

                    'Length Condition End
                End If

            Next
            blnRefresh = True
            Return True
        End Function

        Private Function Insert_Update_InputData(ByVal spRowID As String, ByVal sInp_Data As String) As Boolean
            Dim sInp_ArrayMain(), sInp_ArraySub(), sInp_FinalArray(), sQLQuery As String

            If sInp_Data = "" Then Return True
            sInp_ArrayMain = Split(sInp_Data, "&")

            For M = 0 To sInp_ArrayMain.Length - 1
                If sInp_ArrayMain(M) = "" Then Continue For

                sInp_ArraySub = Split(sInp_ArrayMain(M), "$")

                For S = 0 To sInp_ArraySub.Length - 1
                    If sInp_ArraySub(S) = "" Then Continue For

                    sInp_FinalArray = Split(sInp_ArraySub(S), "^")
                    If sInp_FinalArray(0) = "" Then Continue For
                    sQLQuery = "Select pRowID from VPOFeedBackInp Where MRPInputDataKeyID='" & Trim(sInp_FinalArray(0)) & "' And VPOFeedBackHdrID='" & spRowID & "'"
                    DataSet = CommonFxn.GetData(sQLQuery)
                    If IsNothing(DataSet) Then Return False

                    Dim VPOFeedBackInppRowID As String
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        VPOFeedBackInppRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))
                        'Update Input Entry Start
                        sQLQuery = "Update VPOFeedBackInp Set "
                        sQLQuery &= " Qty=" & Val(sInp_FinalArray(1)) & ""
                        sQLQuery &= ",recEnable=1,recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' "
                        sQLQuery &= " Where pRowID='" & Trim(VPOFeedBackInppRowID) & "' "
                        If CommonFxn.ExecuteQuery(sQLQuery) < 0 Then
                            ErrorCode2Msg("Could not update FeedBack Input Data!")
                            Return False
                        End If
                        'Update Input Entry End
                    Else
                        'Insert Input Entry Start
                        VPOFeedBackInppRowID = CommonFxn.GenerateNewID("VPOFeedBackInp")
                        sQLQuery = "Insert Into VPOFeedBackInp(pRowID,LocID,VPOFeedBackHdrID,MRPInputDataKeyID,Qty,recEnable,recDirty,recAddUser,recAddDt,recUser,recDt)Values "
                        sQLQuery &= "('" & VPOFeedBackInppRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & spRowID & "','" & Trim(sInp_FinalArray(0)) & "', "
                        sQLQuery &= "" & Val(sInp_FinalArray(1)) & ","
                        sQLQuery &= "1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',GetDate()"
                        sQLQuery &= ")"
                        If CommonFxn.ExecuteQuery(sQLQuery, VPOFeedBackInppRowID, "Insertion", "VPOFeedBackInp") < 0 Then
                            ErrorCode2Msg("Could not Insert FeedBack Input Entry!")
                            Return False
                        End If
                        'Insert Input Entry Start
                    End If

                Next


            Next

            Return True
        End Function

        Private Function Insert_Update_OutputData(ByVal spRowID As String, ByVal sOut_Data As String) As Boolean
            Dim sOut_ArrayMain(), sOut_ArraySub(), sOut_FinalArray(), sQLQuery As String

            If sOut_Data = "" Then Return True
            sOut_ArrayMain = Split(sOut_Data, "&")

            For M = 0 To sOut_ArrayMain.Length - 1
                If sOut_ArrayMain(M) = "" Then Continue For

                sOut_ArraySub = Split(sOut_ArrayMain(M), "$")

                For S = 0 To sOut_ArraySub.Length - 1
                    If sOut_ArraySub(S) = "" Then Continue For

                    sOut_FinalArray = Split(sOut_ArraySub(S), "^")
                    If sOut_FinalArray(0) = "" Then Continue For
                    sQLQuery = "Select pRowID from VPOFeedBackOut Where MRPOutputDataKeyID='" & Trim(sOut_FinalArray(0)) & "' And VPOFeedBackHdrID='" & spRowID & "'"
                    DataSet = CommonFxn.GetData(sQLQuery)
                    If IsNothing(DataSet) Then Return False

                    Dim VPOFeedBackInppRowID As String
                    If DataSet.Tables(0).Rows.Count > 0 Then
                        VPOFeedBackInppRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))
                        'Update Input Entry Start
                        sQLQuery = "Update VPOFeedBackOut Set "
                        sQLQuery &= " Qty=" & Val(sOut_FinalArray(1)) & ""
                        sQLQuery &= ",recEnable=1,recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' "
                        sQLQuery &= " Where pRowID='" & Trim(VPOFeedBackInppRowID) & "' "
                        If CommonFxn.ExecuteQuery(sQLQuery) < 0 Then
                            ErrorCode2Msg("Could not update FeedBack Output Data!")
                            Return False
                        End If
                        'Update Input Entry End
                    Else
                        'Insert Input Entry Start
                        VPOFeedBackInppRowID = CommonFxn.GenerateNewID("VPOFeedBackOut")
                        sQLQuery = "Insert Into VPOFeedBackOut(pRowID,LocID,VPOFeedBackHdrID,MRPOutputDataKeyID,Qty,recEnable,recDirty,recAddUser,recAddDt,recUser,recDt)Values "
                        sQLQuery &= "('" & VPOFeedBackInppRowID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & spRowID & "','" & Trim(sOut_FinalArray(0)) & "', "
                        sQLQuery &= "" & Val(sOut_FinalArray(1)) & ","
                        sQLQuery &= "1,1,'" & CommonFxn.User.ID & "',Getdate(),'" & CommonFxn.User.ID & "',GetDate()"
                        sQLQuery &= ")"
                        If CommonFxn.ExecuteQuery(sQLQuery, VPOFeedBackInppRowID, "Insertion", "VPOFeedBackInp") < 0 Then
                            ErrorCode2Msg("Could not Insert FeedBack Output Entry!")
                            Return False
                        End If
                        'Insert Input Entry Start
                    End If

                Next


            Next

            Return True
        End Function

#End Region

#Region " Server Click "
        'Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
        '    intSelectedPage = 0
        'End Sub
#End Region

#Region "HTML Data"
        Public Sub VPO_FeedBackEntryPart()

            If Not BlnView Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOFeedBackDetails")
            'Header Part Start
            If IsNothing(dtVPO_Hdr) Then Exit Sub
            If dtVPO_Hdr.Rows.Count < 1 Then Exit Sub

            Response.Write("<tr height='22px'>")
            Response.Write("<td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext2' valign='middle'>&nbsp;Company&nbsp;</td>")
            Response.Write("<td  width='30%' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(dtVPO_Hdr.Rows(0).Item("CompanyName")) & "</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~02")) & "&nbsp;</td> ")
            Response.Write("<td width='30%' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(dtVPO_Hdr.Rows(0).Item("VendorName")) & "	")
            Response.Write("<input type='hidden' id='txtVendorID' name='txtVendorID' readonly class='InputNoBorder questext2 Bold'  & value='" & Trim(dtVPO_Hdr.Rows(0).Item("VendorID")) & "' style='width: 150px' TabIndex='2' /></td>")
            Response.Write("<input type='hidden' id='txtVendorName' name='txtVendorName' readonly class='InputNoBorder questext2 Bold'  & value='" & Trim(dtVPO_Hdr.Rows(0).Item("VendorName")) & "' style='width: 150px' TabIndex='2' /></td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~20")) & "&nbsp;</td>")
            Response.Write("<td nowrap  class='BorderRight BorderBottom questext2' >&nbsp;" & CommonFxn.DateCheck.DateToString(dtVPO_Hdr.Rows(0).Item("VPODate")) & "</td>")
            Response.Write("</tr>")
            Response.Write("<tr  height='22px'>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~16")) & " Status&nbsp;</td> ")
            Response.Write("<td width='30%' class='BorderRight BorderBottom'>")
            Dim strValue, strToolTip As String
            strValue = FrontObject.VPOStatus(Val(dtVPO_Hdr.Rows(0).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
            strToolTip = ""
            If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                strToolTip = IIf(dtVPO_Hdr.Rows(0).Item("Status") = "50" And Trim(dtVPO_Hdr.Rows(0).Item("CancelReason")) <> "", "title='header=[Cancelled] body=[" & Replace(Trim(dtVPO_Hdr.Rows(0).Item("CancelReason")), "'", "&#039;") & "]'", "")
            End If
            Response.Write("&nbsp;<span class='Bold questext2'>" & FrontObject.removeZeros(dtVPO_Hdr.Rows(0).Item("pRowID"), 3) & "</span>")
            Response.Write("&nbsp;<span class='ErrorMessage Bold' " & strToolTip & "><sup>" & strValue & "</sup></span>")
            Response.Write("</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Delivery Place&nbsp;</td> ")
            Response.Write("<td width='30%' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(dtVPO_Hdr.Rows(0).Item("DelvPlaceName")) & "</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~21")) & " &nbsp;</td>")
            Response.Write("<td nowrap  class='BorderRight BorderBottom questext2' >&nbsp;" & CommonFxn.DateCheck.DateToString(dtVPO_Hdr.Rows(0).Item("DelvDate")) & "")
            Response.Write(" </tr>")
            Response.Write(" <tr  height='22px'>")
            Response.Write(" <td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Production Activity&nbsp;</td> ")
            Response.Write(" <td  width='30%' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(dtVPO_Hdr.Rows(0).Item("PActivityName")) & "</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;Item Code &nbsp;</td>")
            Response.Write("<td  width='30%' class='BorderRight BorderBottom questext2'>&nbsp;" & Trim(dtVPO_Hdr.Rows(0).Item("ItemName")) & "</td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle' nowrap>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID)) & "&nbsp;</td>")
            Response.Write("<td  class='BorderRight BorderBottom'>&nbsp;")
            Response.Write("<input type='text' id='txtIIPONo' name='txtIIPONo' readonly class='InputNoBorder questext2 Bold'  & value='" & Replace(dtVPO_Hdr.Rows(0).Item("IIVPONo"), "'", "&#39;") & "' style='width: 150px' TabIndex='2' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write(" <tr  height='22px'>")
            Response.Write(" <td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;MRP No&nbsp;</td> ")
            If dtCostSheet.Rows.Count > 0 Then
                strValue = FrontObject.VPOStatus(Val(dtCostSheet.Rows(0).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
            End If
            
            Response.Write(" <td  width='30%' class='BorderRight BorderBottom questext2 Bold' " & strValue & ">&nbsp;" & IIf(dtCostSheet.Rows.Count > 0, FrontObject.removeZeros(dtCostSheet.Rows(0).Item("MRP_RowID"), 3), "") & " ")
            Response.Write("<span class='ErrorMessage Bold'><sup>" & strValue & "</sup></span>")
            Response.Write("</td>")
            Response.Write("</tr>")
            'Header End


            Response.Write("<tr><td class='FourPX' valign='middle' colspan='6'>&nbsp;</td></tr>")
            Response.Write("<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
            Response.Write("<tr><td class='NinePX' colspan='6'>")


            Response.Write("<table name='VPOFeedBack_Tbl' id='VPOFeedBack_Tbl' " _
                  & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                  & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='22'>")

            Response.Write("<td colspan='1' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & "VPOFeedBackDetails" & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImgVPOFeedBackDetails' id='exImgVPOFeedBackDetails' />")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOFeedBackDetails" & Chr(34) & ", true)'>")
            Response.Write("FeedBack Details</a>")
            Response.Write("</td>")



            Response.Write("<td id='exVPOFeedBackDetails' name='exVPOFeedBackDetails' " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='5' align='right' class='BorderTopSilver'>&nbsp;")


            



            If BlnAdd Then
                Response.Write("<a href='javascript:VPOAddFeedBack_OnClick();' class='AncHomePage XXSmall' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Add FeedBack") & ">Add FeedBack</a>")
            End If

            Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
            Response.Write("</td>")

            Response.Write("<td id='exVPOFeedBackDetailsNot' name='exVPOFeedBackDetailsNot' " _
                         & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                         & " colspan='5' align='right' class='BorderTopSilver'>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")
            Response.Write("<tr  id='exVPOFeedBackDetails' name='exVPOFeedBackDetails'><td colspan='7' align='left' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' width='100%'>")
            Response.Write("<input type='hidden' name='hdVPOpROWID' id='hdVPOpROWID' value='" & strVPOpRowID & "' />")
            Response.Write("<input type='hidden' name='hdMRPRefID' id='hdMRPRefID' value='" & strMRPCostSheetID & "' />")
            Response.Write("<input type='hidden' name='hdDeletePer' id='hdDeletePer' value='" & IIf(BlnDelete, "1", "0") & "' />")

            Response.Write("<input type='hidden' name='hdInsertUpdateFeedBack' id='hdInsertUpdateFeedBack' value='' />")
            Response.Write("<table name='VPOFeedBackDynamic_Tbl' id='VPOFeedBackDynamic_Tbl' cellspacing='0' cellpadding='1' width='100%' border='0'")
            Response.Write("</td></tr>")
            Response.Write("<tr><td class='BorderTopSilver' colspan='7' width='100%'></td></tr>")
            Response.Write("</table>")

            Response.Write("</td></tr>")
        End Sub

        Public Sub MRP_Search()

            If IsNothing(dtVPO_VPOList) Then Exit Sub

            Response.Write("<tr><td class='NinePX' colspan='6'>")
            Response.Write("<table name='MRPrefSearch_Tbl' id='MRPrefSearch_Tbl' cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td  valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>S.No.</td>")
            Response.Write("<td  valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>VPO No</td>")
            Response.Write("<td  valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Company</td>")
            Response.Write("<td  valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Production Unit</td>")
            Response.Write("<td  valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Production Activity</td>")
            Response.Write("<td  valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item Code</td>")
            Response.Write("</tr>")

            If dtVPO_VPOList.Rows.Count > 0 Then
                Dim strVPONo, strAnchorString As String

                For I = 0 To dtVPO_VPOList.Rows.Count - 1
                    Response.Write("<tr height='22'>")
                    strAnchorString = "javascript:VPO_select(" & Chr(34) & strPOItemDtlpRowID & Chr(34) & "," & Chr(34) & strPActivityID & Chr(34) & "," & Chr(34) & Trim(dtVPO_VPOList.Rows(I).Item("MRPCOSTSheetID")) & Chr(34) & "," & Chr(34) & dtVPO_VPOList.Rows(I).Item("VPOHdrID") & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")"
                    Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderBottomSilver'>")
                    Response.Write("<a  class='AncHomePage' href='" & strAnchorString & "'>" & Trim(I + 1) & "</a>")
                    Response.Write("</td>")
                    Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderBottomSilver'>")
                    strVPONo = IIf(Trim(dtVPO_VPOList.Rows(I).Item("IIVPONo")) <> "", Trim(dtVPO_VPOList.Rows(I).Item("IIVPONo")), FrontObject.removeZeros(dtVPO_VPOList.Rows(I).Item("VPOHdrID"), 3))
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(strVPONo) & "</a>")
                    Response.Write("</td>")

                    Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderBottomSilver'>")
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(dtVPO_VPOList.Rows(I).Item("Company")) & "</a>")
                    Response.Write("</td>")

                    Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderBottomSilver'>")
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(dtVPO_VPOList.Rows(I).Item("Vendor")) & "</a>")
                    Response.Write("</td>")

                    Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderBottomSilver'>")
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(dtVPO_VPOList.Rows(I).Item("PActivityName")) & "</a>")
                    Response.Write("</td>")

                    Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderBottomSilver'>")
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(dtVPO_VPOList.Rows(I).Item("ItemCode")) & "</a>")
                    Response.Write("</td>")

                    Response.Write("</tr>")
                Next
            End If

            Response.Write("</table>")

            Response.Write("</td></tr>")
        End Sub
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/BuyerEaseBH.VPOFeedBack,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("VPOFeedBack", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/VPOFeedBack.js")
            '' ----------------------------------------------------------------------
            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('VPOFeedBack', VPOFeedBack, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------


            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)


            If blnRefresh Then
                sbScript.Append("var oObj, oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)

                sbScript.Append("   oObj = GetParentObjectByID('btnPageReload');" & vbNewLine)

                sbScript.Append("   if(oObj != null) oObj.onclick();" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)


            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------





            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ''PutHeading in FeedBack Table
            sbScript.Append(" VPOFeedBack_Heading(); " & vbNewLine)

            ''PutHeading in FeedBack Table

            'FeedBackBind
            Dim sFeedBackData, sInpHTML, sOutHTML As String
            Dim dRow_I(), dRow_O() As DataRow
            sFeedBackData = "" : sInpHTML = "" : sOutHTML = ""
            If Not (dtFeedBack_Hdr) Is Nothing Then

                If dtFeedBack_Hdr.Rows.Count > 0 Then


                    For I = 0 To dtFeedBack_Hdr.Rows.Count - 1
                        sInpHTML = ""
                        sOutHTML = ""
                        'Input Data Bind
                        If Not (dtFeedBack_Inp) Is Nothing Then
                            dRow_I = dtFeedBack_Inp.Select("FeedBackHdrID='" & Trim(dtFeedBack_Hdr.Rows(I).Item("pRowID")) & "'")
                            If dRow_I.Length > 0 Then
                                For Inp = 0 To dRow_I.Length - 1
                                    sInpHTML &= "" & Trim(dRow_I(Inp).Item("MRPInputDataKeyID")) & "~" '0 Index MRP Input pRowID
                                    sInpHTML &= "" & Trim(dRow_I(Inp).Item("MaterialID")) & "~" '1 Index
                                    sInpHTML &= "" & Trim(dRow_I(Inp).Item("ItemName")) & "~" '2 Index
                                    sInpHTML &= "" & Val(dRow_I(Inp).Item("EnterQty")) & "~" '3 Index
                                    sInpHTML &= "" & Val(dRow_I(Inp).Item("MaxQty")) & "~" '4 Index
                                    sInpHTML &= "" & Trim(dRow_I(Inp).Item("CUnitID")) & "~" '5 Index
                                    sInpHTML &= "" & Trim(dRow_I(Inp).Item("CUnitName")) & "~" '6 Index
                                    sInpHTML &= "" & Val(dRow_I(Inp).Item("numval1")) & "~" '7 Index
                                    If Inp < dRow_I.Length - 1 Then sInpHTML &= "|"
                                Next
                            End If
                        End If
                        'Input Data Bind

                        'Output Data Bind
                        If Not (dtFeedBack_Out) Is Nothing Then
                            dRow_O = dtFeedBack_Out.Select("FeedBackHdrID='" & Trim(dtFeedBack_Hdr.Rows(I).Item("pRowID")) & "'")
                            If dRow_O.Length > 0 Then
                                For Inp = 0 To dRow_O.Length - 1
                                    sOutHTML &= "" & Trim(dRow_O(Inp).Item("MRPOutputDataKeyID")) & "~" '0 Index MRP Input pRowID
                                    sOutHTML &= "" & Trim(dRow_O(Inp).Item("MaterialID")) & "~" '1 Index
                                    sOutHTML &= "" & Trim(dRow_O(Inp).Item("ItemName")) & "~" '2 Index
                                    sOutHTML &= "" & Val(dRow_O(Inp).Item("EnterQty")) & "~" '3 Index
                                    sOutHTML &= "" & Val(dRow_O(Inp).Item("MaxQty")) & "~" '4 Index
                                    sOutHTML &= "" & Trim(dRow_O(Inp).Item("CUnitID")) & "~" '5 Index
                                    sOutHTML &= "" & Trim(dRow_O(Inp).Item("CUnitName")) & "~" '6 Index
                                    sOutHTML &= "" & Trim(dRow_O(Inp).Item("AddOnInfo")) & "~" '7 Index
                                    If Inp < dRow_O.Length - 1 Then sOutHTML &= "|"
                                Next
                            End If
                        End If
                        'Output Data Bind




                        sFeedBackData &= " VPOFeedBack_AddNewRow("
                        sFeedBackData &= "'" & Trim(dtFeedBack_Hdr.Rows(I).Item("pRowID")) & "',"
                        sFeedBackData &= "'" & CommonFxn.DateCheck.DateToString(dtFeedBack_Hdr.Rows(I).Item("FeedBackDate")) & "',"
                        sFeedBackData &= "'" & Trim(dtFeedBack_Hdr.Rows(I).Item("AddOnInfo")) & "',"
                        sFeedBackData &= "'" & sInpHTML & "','" & sOutHTML & "',1"
                        sFeedBackData &= ");" & vbNewLine
                    Next

                End If

            End If

            sbScript.Append(sFeedBackData & vbNewLine)
            'FeedBackBind

            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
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
    End Class

End Namespace
