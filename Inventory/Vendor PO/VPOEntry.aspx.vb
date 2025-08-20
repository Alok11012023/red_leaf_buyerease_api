
Imports C1.Web.UI.Controls.C1Menu
Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class VPOEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtVPODtl, dt_RawMaterial, dt_RMat_Process, dt_Mat_MRPRef, dtModLog, dtFormConfig, dtCostsheet, dtdtl_Material, dtMaterialProcess, dtMRPRef_JWO, dtMRPRef_I_JWO, dtMRPRef_O_JWO, dt_TaxCalculation, dt_PaymentMode, dt_Email, dt_TermsAndConditions, dt_ChallanDtl As DataTable
        Public strVPOTypeID, strpRowIDHdr, strIIVPONo As String
        Public strOptionID, strRemoveStatus, strQry, strCommunityID, strCaptionConfigPrefix, strAuditLog As String

        'MRP Ref For JWO And IWO
        Public strMRPCostSheetID, strPActivityID, strPActivityName, strItemID, strItemDescr, strColorID, strColorName, strSizeGroupID, strSizeGroup, strItemAddOn As String
        Public strVPOTypeDescr, strVPOCaptionMainID, strsql, strVPOName, strVenderName, strVendorAbbr, sCompanyID, sFinID As String
        Public intDtFormat, intMode, iVPOMode, iReadonly, intButton, intCloseMe, iReadonlyMode, iInsertFlag, IsTabView As Integer
        Public blnRefresh, blnAddMaterial, blnAddMRPRef As Boolean
        Public blnShowCommercialInfo, blnShowCustomer, blnShowVendor, IsVPOApprovalEnabled, blnShowSendMailDialog, blnPrint As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

        'MRP Ref Dynamic in VPO By CSID Query String ---------------By DK 01Dec 2014
        Public sCSID_Mainstr, sCSID_MainArray(), sCSID_Materialstr, sCSID_MaterialArray(), sCSID_VenID, sCSID_VenName, sValidationMsg As String
        Public iCSID_Mode, IsApprovalStatus As Integer
        Public strTaxesCalculation As String = "TaxesCalculation"
        Public sTermsAndConditions As String = "TermsAndConditions"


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

#Region "VPO Page Load"
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(VPOEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            strOptionID = Trim(Request("OptionID"))

            strCommunityID = Trim(Request("CommunityID"))

            'VPO Detail MainID And Caption By Deepak 07 Oct,2014
            strIIVPONo = ""
            strVPOCaptionMainID = Trim(Request("VPOMainID")) 'Use For VPO Caption Type And Code Generation
            strVPOTypeID = Trim(Request("VPOID")) 'Use For VPO Type ID
            strpRowIDHdr = Trim(Request("pRowID")) 'If in Edit Mode VPOHdr pRowID
            strVPOTypeDescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~01")
            strVPOName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~03")
            strVenderName = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~02")
            strVendorAbbr = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~16")
            sValidationMsg = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID))
            'VPO Detail MainID And Caption By Deepak 07 Oct,2014

            btnAddVPO.Value = strVPOName
            If Not CommonFxn.CheckUserState(Request.RawUrl, Trim(strOptionID)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")


            intMode = Val(Request("VPOMode"))
            If strOptionID = "" Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            If Not IsPostBack Then If Not LoadCommonObject() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            If intMode = 2 Then
                If Not LoadDataTables(strpRowIDHdr) Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            Else
                iReadonlyMode = 1
            End If

            ErrorCode2Msg()
            'Add New VPO And VPO Validation


            btnAddVPO.Attributes.Add("onclick", "return CallAddVPOButton('" & strVPOTypeID & "','" & If(CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID), "1", "0") & "','" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID)) & "'," & Val(intDtFormat) & ")")
            btnSubmit.Attributes.Add("onclick", "return callSubmit('" & strVPOTypeID & "','" & CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID) & "')")
            cboCurrency.Attributes.Add("onChange", " return OnChangeCurrency();")

            'btnApprove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to APPROVE the " & strVPOTypeDescr & " !') ")
            btnApprove.Attributes.Add("onclick", "return ApprovalValidation(); ")
            'btnReady.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to Ready the " & strVPOTypeDescr & " !') ")
            btnReady.Attributes.Add("onclick", "return ApprovalValidation(); ")
            btnClose.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CLOSE the " & strVPOTypeDescr & " ! ') ")
            btnHold.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to HOLD the work for " & strVPOTypeDescr & " ! ') ")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the " & strVPOTypeDescr & " ! ') ")
            'btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the " & strVPOTypeDescr & " ! ') ")
            btnCancel.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to CANCEL the " & strVPOTypeDescr & " ! ') ")
            'Add New VPO And VPO Validation

            'MRP Ref Dynamic in VPO By CSID Query String ---------------By DK 01Dec 2014
            iCSID_Mode = 0
            sCSID_Mainstr = Trim(Request("CSID")) 'Use Direct Generate PO (MRP To Supplier)
            If Trim(sCSID_Mainstr) <> "" And strVPOTypeID = "01" Then
                sCSID_MainArray = sCSID_Mainstr.Split("|")
                iCSID_Mode = 1
            End If
            'MRP Ref Dynamic in VPO By CSID Query String ---------------By DK 01Dec 2014

            Me.Title = strVPOTypeDescr

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender

            dtFormConfig = FrontObject.GetFormConfig("VPOENTRY")
            If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then IsTabView = FrontObject.GetTabConfig("VPOENTRY")

            ' ----- Load Documents Menu ----------------------------------------
            BuildDocMenu()
            ' ------------------------------------------------------------------

            ' ----- Build Client Side Script -----------------------------------
            BuildClientSideScript()
            ' ------------------------------------------------------------------
        End Sub
#End Region

#Region "VPO Header Part Addition"
        Private Sub btnAddVPO_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAddVPO.ServerClick
            Dim strVendorID, strCompanyID, strStatus, strNewpRowIDHdr, strGenerateNumber, strVPOdate, strDelvDate, strDelvPlace, strCurrencyID, strPActivity, strPaymentTermID As String
            strVendorID = "" : strCompanyID = "" : strStatus = "00" : strGenerateNumber = "" : strPActivity = "" : strIIVPONo = "" : strPaymentTermID = ""
            If cboCompany.Items.Count > 0 Then
                strCompanyID = cboCompany.SelectedValue
            End If


            '-- Check if VPO No. If Not Exist Then Create ---------------------------------------By Deepak 07 Oct,2014
            Dim Ds As DataSet

            If CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID) Then
                strIIVPONO = Trim(Request("txtIIPONo"))
                strQry = " Select pRowID,VPODate from VPOHdr Where VPOTypeID='" & strVPOTypeID & "' And  Isnull(IIVPoNo,'')<>'' And Isnull(IIVPoNo,'') = '" & strIIVPONo & "' "
                Ds = CommonFxn.GetData(strQry)

                If Ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID & "")) & " (" & Trim(strIIVPONo) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(Ds.Tables(0).Rows(0).Item("VPODate"), intDtFormat, True, True) & ". " _
                        & "Cannot " & strVPOName & ".")
                    Exit Sub
                End If
            End If
            '-- Check if VPO No. If Not Exist Then Create ---------------------------------------By Deepak 07 Oct,2014


            'DataBase Connect-----------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            'DataBase Connect-----------------------------------------------------------
            strVPOdate = Request("txtReciptDate")
            strDelvDate = Request("txtDelvDate")
            strDelvPlace = Trim(Request("hdhdDelvPlaceID"))
            strVendorID = Trim(Request("hdVendorID"))
            strCurrencyID = cboCurrency.SelectedValue
            strPaymentTermID = cboPaymentTerm.SelectedValue

            'Generate New Row Number
            strNewpRowIDHdr = CommonFxn.GenerateNewID("VPOHdr")
            'Generate New Row Number

            strQry = " Insert into VPOHdr (pRowID, LocID, CommunityID, VPOTypeID, VPODate,DelvDate , CompanyID, VendorID, " & _
                     " Status, recEnable, recUser, recDt,CancelID,CancelReason,IIVPONo,DelvPlace,VPOSrNo,VPORemark,recDirty,recAddUser,recAddDt,VendorContact,CurrencyID,PActivity,PaymentTermID) "
            strQry &= " Values('" & strNewpRowIDHdr & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', "
            strQry &= " '', '" & strVPOTypeID & "'," & IIf(strVPOdate <> "", CommonFxn.DateCheck.GetStr2DateToSave(strVPOdate), "GetDate()") & "," & IIf(strDelvDate <> "", CommonFxn.DateCheck.GetStr2DateToSave(strDelvDate), "Null") & ",'" & strCompanyID & "', '" & strVendorID & "', '" & strStatus & "' ,1, '" & CommonFxn.User.ID & "', getDate(),'','','" & Trim(strIIVPONo) & "','" & IIf(strDelvPlace <> "", strDelvPlace, "") & "',0,'',1,'" & CommonFxn.User.ID & "',getDate(),'','" & IIf(strCurrencyID <> "", strCurrencyID, "") & "','" & strPActivity & "'," & IIf(Trim(strPaymentTermID) = "", "Null", "'" & strPaymentTermID & "'") & ")"
            'Added tracking into DataAudit by Vivek Singh 23-jan-2016
            If CommonFxn.ExecuteQuery(strQry, strNewpRowIDHdr, "Insert :  " & strVenderName & "", "VPOHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate " & strVPOTypeDescr & "!!")
                Exit Sub
            End If


            '----------------------------------------------VPOSrNo-----------------------
            CommonFxn.CodeGenerationLogic.GenerateNumber(strVPOCaptionMainID, strNewpRowIDHdr)
            '----------------------------------------------VPOSrNo-----------------------

            'MRP To VPO Entry Part--------------------------------By DK 01Dec 2014
            If Not MRPToVPO_MaterialEntry(strNewpRowIDHdr, strDelvPlace, strDelvDate) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Insert MRP Ref Material Data!!")
                Exit Sub
            End If
            'MRP To VPO Entry Part--------------------------------By DK 01Dec 2014

            'Default Terms & Conditions---------------------------By DK 04APR 2015
            If ("_01_11_31_").IndexOf(strVPOTypeID) > 0 Then
                If LoadDefaultTermAndCondition() Then
                    If Not Save_TaxCalculation(strNewpRowIDHdr) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Insert Default Tax Calculation Head!!")
                        Exit Sub
                    End If

                    If Not Save_TermsAndConditions(strNewpRowIDHdr) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Insert terms and conditions!!")
                        Exit Sub
                    End If
                End If
            End If
            'Default Terms & Conditions---------------------------By DK 04APR 2015

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            iInsertFlag = 1
            blnRefresh = True
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", " VPO_AfterHeader('" & strNewpRowIDHdr & "','" & strOptionID & "','" & strVPOCaptionMainID & "','" & strVPOTypeID & "');", True)
        End Sub

        Private Sub btnRefresh_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRefresh.ServerClick
            blnRefresh = True
        End Sub

        Private Function MRPToVPO_MaterialEntry(ByVal strVPO_HdrID As String, ByVal strDelv_PlaceID As String, ByVal strDelv_Date As String) As Boolean
            Dim SubArray(), sCSID, sRMID As String
            Dim iMat_Type As Integer
            If iCSID_Mode = 0 Then Return True
            If sCSID_MainArray.Length < 1 Then
                ErrorCode2Msg("Material Detail No Exists!!")
                Return False
            End If

            If iCSID_Mode = 1 And strVPOTypeID = "01" And sCSID_MainArray.Length > 0 Then




                sCSID = "" : sRMID = ""
                For L = 0 To sCSID_MainArray.Length - 1
                    SubArray = sCSID_MainArray(L).Split("~")
                    If SubArray.Length < 1 Then Continue For
                    iMat_Type = Val(SubArray(0))
                    If iMat_Type = 0 Then
                        If sCSID <> "" Then sCSID &= ","
                        sCSID &= "'" & SubArray(1) & "'"
                    Else
                        If sRMID <> "" Then sRMID &= ","
                        sRMID &= "'" & SubArray(2) & "'"
                    End If

                Next

                If sCSID <> "" Then
                    strsql &= "Select *, "
                    strsql &= "(Isnull(TConsumptionQty,0)-Isnull(ARefQty,0)) As OrderQty, "
                    strsql &= "(Isnull(TConsumptionQty,0)-Isnull(ARefQty,0))*Isnull(MRPRate,0) As TotalAmount, "
                    strsql &= " '0'+'^'+CS_RowID+'^^'+Convert(varchar,Isnull(TConsumptionQty,0)-Isnull(ARefQty,0))+'^'+Convert(varchar,Isnull(MRPRate,0))+'^1^^'+Convert(varchar,Isnull(TConsumptionQty,0)-Isnull(ARefQty,0)) As MRPRef "
                    strsql &= " From ("
                    strsql &= "Select 0 As SNo,'N' As pRowID,'" & strVPO_HdrID & "' As VPOHdrID,"
                    strsql &= "Isnull(CS.MaterialID,'') As ItemID,Isnull(CS.CUnitID,'') as Mat_CUnitID,"
                    strsql &= "(Case When Isnull(Mst.PurchUnitID2,'')='' then Isnull(Mst.PurchUnitID,'') Else Isnull(Mst.PurchUnitID2,'') End) As PurUnit,0 As QtySet,"
                    strsql &= "Isnull(CS.Rate,0) As ItemPrice,'00' As Status,1 As recEnable,1 As recDirty,0 As RQty,"
                    strsql &= "Isnull(CS.AddOnInfo,'') As Mat_AddOn, "
                    strsql &= "Isnull(CS.ColorID,'') As Mat_ColorID,(CS.MaterialWidth) As Mat_Width,'" & strDelv_PlaceID & "' As Mat_DPlaceID," & IIf(strDelv_Date <> "", CommonFxn.DateCheck.GetStr2DateToSave(strDelv_Date), "Null") & " As Mat_DelvDate,"

                    'strsql &= "'0'+'^'+CS.pRowID+'^^'+Convert(varchar,Isnull(CS.TotalConsumptionQty,0))+'^'+Convert(varchar,Isnull(CS.Rate,0))+'^1^^'+Convert(varchar,Isnull(CS.TotalConsumptionQty,0)) As MRPRef "

                    strsql &= "CS.pRowID As CS_RowID,'' As RM_RowID,Isnull(CS.Rate,0) As MRPRate,Isnull(CS.TotalConsumptionQty,0) As TConsumptionQty, "
                    strsql &= "Isnull((Select Sum(Isnull(VRef.ActualRefQty,0)) from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID "
                    strsql &= "Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID   Where VHDR.VPOTypeID='01'  And VRef.recEnable=1 And VDTL.recEnable=1 And Isnull(VRef.MRPCostSheetID,'')=CS.pRowID),0) As ARefQty "

                    strsql &= " from POMRPCostSheet CS"
                    strsql &= " Left Join VwMaterialMst Mst on Mst.pRowID=Isnull(CS.MaterialID,'')"
                    strsql &= " Where CS.ComponentType=1  "
                    strsql &= " And CS.recEnable=1 And CS.Buy = 0 And CS.pRowID In (" & sCSID & ") "

                    strsql &= " ) As T Where (Isnull(TConsumptionQty,0)-Isnull(ARefQty,0))>0 "

                End If


                If sCSID <> "" And sRMID <> "" Then strsql &= " Union "

                If sRMID <> "" Then
                    strsql &= "Select *, "
                    strsql &= "(Isnull(TConsumptionQty,0)-Isnull(ARefQty,0)) As OrderQty,"
                    strsql &= "(Isnull(TConsumptionQty,0)-Isnull(ARefQty,0))*Isnull(MRPRate,0) As TotalAmount,"
                    strsql &= "'1'+'^'+CS_RowID+'^'+RM_RowID+'^'+Convert(varchar,(Isnull(TConsumptionQty,0)-Isnull(ARefQty,0)))+'^'+Convert(varchar,Isnull(MRPRate,0))+'^1'+'^^'+ Convert(varchar,(Isnull(TConsumptionQty,0)-Isnull(ARefQty,0))) As MRPRef "
                    strsql &= " From ("
                    strsql &= " Select 0 SNo,'N' As pRowID,'" & strVPO_HdrID & "' As VPOHdrID, "
                    strsql &= " Isnull(RM.RMaterialID,'') As ItemID,Isnull(RM.CUnitID,'') as Mat_CUnitID, "
                    strsql &= " (Case When Isnull(RMst.PurchUnitID2,'')='' then Isnull(RMst.PurchUnitID,'') Else Isnull(RMst.PurchUnitID2,'') End) As PurUnit,0 As QtySet, "
                    strsql &= " Isnull(RM.Rate,0) As ItemPrice,'00' As Status,1 As recEnable,1 As recDirty,0 As RQty, "
                    strsql &= " '' As Mat_AddOn, "
                    strsql &= " Isnull(RM.ColorID,'') As Mat_ColorID,(RM.Width) As Mat_Width,'" & strDelv_PlaceID & "' As Mat_DPlaceID," & IIf(strDelv_Date <> "", CommonFxn.DateCheck.GetStr2DateToSave(strDelv_Date), "Null") & " As Mat_DelvDate, "
                    'strsql &= " '1'+'^'+CS.pRowID+'^'+RM.pRowID+'^'+Convert(varchar,Isnull(RM.ReqTotalQTY,0))+'^'+Convert(varchar,Isnull(RM.Rate,0))+'^1'+'^^'+Convert(varchar,Isnull(RM.ReqTotalQTY,0)) As MRPRef "
                    strsql &= " CS.pRowID As CS_RowID,RM.pRowID As RM_RowID,Isnull(RM.Rate,0) AS MRPRate,Isnull(RM.ReqTotalQTY,0) As TConsumptionQty, "
                    strsql &= " (Select Sum(Isnull(VRef.ActualRefQty,0)) from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID "
                    strsql &= " Where VHDR.VPOTypeID='01' And VRef.MRPCostsheetID=CS.pRowID And VRef.MRPRawMaterialID= RM.pRowID  "
                    strsql &= " And VRef.recEnable=1 And VDTL.recEnable=1) As ARefQty "
                    strsql &= " from POMRPRawMaterial RM "
                    strsql &= " Left Join VwMaterialMst RMst on RMst.pRowID=Isnull(RM.RMaterialID,'') "
                    strsql &= " Left Join  POMRPCostSheet CS On CS.pRowID=RM.POMRPCSID "
                    strsql &= " Where "
                    strsql &= " RM.recEnable=1 And RM.pRowID In (" & sRMID & ")"

                    strsql &= " ) As T Where (Isnull(TConsumptionQty,0)-Isnull(ARefQty,0))>0 "
                End If

                DataSet = CommonFxn.GetData(strsql)
                If IsNothing(DataSet) Then
                    ErrorCode2Msg("Material Detail No Exists MRP!!")
                    Return False
                End If

                If DataSet.Tables(0).Rows.Count < 1 Then
                    ErrorCode2Msg("Material Detail No Exists MRP!!")
                    Return False
                End If


                If Not Save_Material_01(strVPO_HdrID, DataSet.Tables(0)) Then Return False


                Return True
            End If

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
#Region " Tab View Config "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Sub SaveTabConfig(ByVal strFormID As String, ByVal intNewSetting As Int16)
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveTabConfig(strFormID, intNewSetting)
        End Sub
#End Region
#End Region

#Region "Ajax Method"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetStockAvailablity(ByVal iTemType As Integer, ByVal strCompanyID As String, ByVal MaterialID As String, ByVal ColorID As String, ByVal StoreID As String) As String
            Dim strQry, FINID, SizeID As String
            Dim ds As DataSet
            FINID = "" : SizeID = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = "Select [dbo].[StockInHand](" & iTemType & ",'" & strCompanyID & "','" & FINID & "','" & StoreID & "','" & MaterialID & "','" & ColorID & "','" & SizeID & "',GetDate())"

            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return "0"
            Return Val(ds.Tables(0).Rows(0).Item(0))
        End Function


        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetStockDetail(ByVal iTemType As Integer, ByVal strCompanyID As String, ByVal sMaterialID As String, ByVal ColorID As String, ByVal SizeID As String, ByVal StoreID As String) As String
            Dim strQry, FINID, sData As String
            Dim ds As DataSet
            FINID = "" : sData = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = "Select Place.pGenRowID As StoreID,Isnull(Place.MainDescr,'') As StoreDS ,"

            strQry &= "Isnull(sum(StockQty),0) As StockQty "
            strQry &= "from GenMst Place "
            strQry &= "Left Join StockDetail STK on STK.StoreID=Place.pGenRowID  And STK.CompanyID='" & strCompanyID & "' And STK.ItemID='" & sMaterialID & "' And STK.numval1=" & iTemType & " And Isnull(STK.ColorID,'')='" & ColorID & "' " & IIf(SizeID <> "", " And Isnull(" & IIf(iTemType = 0, " STK.SizeID ", " STK.SizeGroupID ") & ",'')='" & SizeID & "' ", "") & " "
            strQry &= "Where Place.GenID='445' And Place.numVal2=1 "
            strQry &= "Group By pGenRowID,Isnull(Place.MainDescr,'') "

            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            For T = 0 To ds.Tables(0).Rows.Count - 1
                sData &= IIf(sData <> "", "|", "")
                sData &= Trim(ds.Tables(0).Rows(T).Item("StoreID"))
                sData &= "~" & Trim(ds.Tables(0).Rows(T).Item("StoreDS"))
                sData &= "~" & Val(ds.Tables(0).Rows(T).Item("StockQty"))
            Next

            Return sData
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMRPRef(ByVal strMRPCoshtSheetID As String, ByVal strPlaceID As String, ByVal strPlace As String) As String
            Dim strQry, strValue As String
            Dim dsMRP As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            If Trim(strMRPCoshtSheetID) = "" Then Return ""


            'New Work
            strQry = "Select MRPHDR.POItemDtlID As POItemDtlID,CS.pRowID As CSID,CS.ComponentID As ActivityID,Activity.MainDescr As Activity,CS.AddOnInfo,CS.RecEnable, "  'POMRPCostSheet Table Feild
            strQry &= " MRPHDR.pRowID As MRPHdrID, "  'POMRPHdr Table Feild
            strQry &= "PODtl.pRowID As POItemDtlID,PODtl.ItemID,PODtl.OrderQty,PODtl.QCQty,PODtl.ProdQTy,Isnull(LTRIM(RTRIM(Style.ItemDescr)),'') As ItemDescr,Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),'') As IntroCode " 'POItemDtl And POItemHdr

            'Color And Size Group
            strQry &= " ,Isnull(Color.MainDescr,'') As ColorName,Isnull(PODtl.ColorID,'') As ColorID,Isnull(Size.MainDescr,'') As SizeGroup,Isnull(PODHdr.SizeGroupID,'') As SizeGroupID, "
            'Color And Size Group

            strQry &= "Isnull(CS.Rate,0) As Rate,Isnull(CS.Numval1,0) As Capacity,Isnull(CS.ComponentFormula,0) As CapacityUnit,Isnull(CS.Consumption,0) As PerUnitRate,Isnull(CS.ComponentValue,0) As ComponentValue "
            strQry &= ""

            strQry &= " from POMRPCOSTSHEET CS "
            strQry &= " Inner Join POMRPHdr MRPHDR on CS.POMRPHdrID=MRPHDR.pRowID " 'MRPHDR To MRPCostSheet

            strQry &= " Left Join POItemDtl PODtl on PODtl.pRowID=MRPHDR.POItemDtlID " 'POMRPHdr To POItemDtl

            strQry &= " Left Join POItemHdr PODHdr on PODHdr.pRowID=PODtl.POItemHdrID " 'POItemDtl To POItemHdr
            strQry &= " Left Join ItemMst Style on Style.pRowID=PODtl.ItemID " 'POItemDtl To ItemMst

            strQry &= " Left Join GenMst Color On Color.pGenRowID=PODtl.ColorID And Color.GenID='010'  " 'POItemDtl To For Color

            strQry &= " Left Join GenMst Size On Size.pGenRowID=PODHdr.SizeGroupID And Size.GenID='025'  " 'POItemDtl To For Size Group

            strQry &= " Left Join GenMst Activity on Activity.pGenRowID=CS.ComponentID And Activity.GenID = '045' And Activity.numVal3 = 3 " 'MRPCostSheet To GenMst From Activity
            strQry &= "Where CS.ComponentType=2 " 'Where Condition

            'strQry &= " And MRPHDR.Status='20' "

            strQry &= " And CS.pRowID='" & strMRPCoshtSheetID & "' "

            'Input Material SQL Query
            strQry &= "          " & Chr(253) & "            "
            strQry &= "SELECT InPut.pRowID, InPut.LocID, InPut.POMRPCostSheetID,InPut.MaterialID, InPut.POMRPProcID,VINP.REMQTY As Quantity, Isnull(InPut.Quantity,0) As TQTY, "
            strQry &= "InPut.recDirty,InPut.recEnable, InPut.recUser, InPut.recDt, InPut.recAddUser, InPut.recAddDt,InPut.numVal1,Isnull(MatColor.MainDescr,'') As ColorDS,Isnull(InPut.ColorID,'') As ColorID,'' As SizeID,'' As SizeDS,Isnull(InPut.MatWidth,0) As MatWidth, "
            strQry &= "Isnull(Mat.ItemDescr,'') As ItemDescr,Isnull(Mat.PurchUnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName,Mat.ItemTypeID,Mat.CategoryID,Mat.Numval1 As IsColor,Mat.Numval2 As IsSize "
            strQry &= "FROM  POMRPInputMaterial InPut "
            strQry &= "Inner Join MRP_INPMATERIAL VINP on VINP.MRP_MATROWID=InPut.pRowID "
            strQry &= "Left Join vwMaterialMst Mat on Mat.pRowID=InPut.MaterialID  "
            strQry &= "Left Join GenMst CUnit On CUnit.pGenRowID=Mat.PurchUnitID And CUnit.GenID='050' "
            strQry &= "Left Join GenMst MatColor On MatColor.pGenRowID=Isnull(InPut.ColorID,'') And MatColor.GenID='010' "
            strQry &= "Where InPut.numVal1=0 And InPut.POMRPCostSheetID='" & strMRPCoshtSheetID & "' "
            strQry &= " Union "
            strQry &= "SELECT InPut.pRowID, InPut.LocID, InPut.POMRPCostSheetID,InPut.MaterialID, InPut.POMRPProcID,VINP.REMQTY As Quantity, InPut.Quantity  As TQTY,"
            strQry &= "InPut.recDirty,InPut.recEnable, InPut.recUser, InPut.recDt, InPut.recAddUser, InPut.recAddDt,InPut.numVal1,Isnull(ItmColor.MainDescr,'') As ColorDS,Isnull(InPut.ColorID,'') As ColorID,Isnull(InPut.SizeID,ISNULL(Item.SizeGroupID, '')) As SizeID,ISNULL(gdSzGrp.MainDescr,'') As SizeDS,0 As MatWidth, "
            strQry &= "Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') As ItemDescr,Isnull(Item.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitID,'' As ItemTypeID,'' As CategoryID,ISNULL(GenP.NumVal2,0) As IsColor,ISNULL(GenP.NumVal3,0) As IsSize "
            strQry &= "FROM  POMRPInputMaterial InPut "
            strQry &= "Inner Join MRP_INPMATERIAL VINP on VINP.MRP_MATROWID=InPut.pRowID "
            strQry &= "Left Join ItemMst Item on Item.pRowID=InPut.MaterialID   "
            strQry &= "Left Join GenMst CUnit On CUnit.pGenRowID=Item.UnitID And CUnit.GenID='050' "
            strQry &= "Left Join GenMst ItmColor On ItmColor.pGenRowID=Isnull(InPut.ColorID,'') And ItmColor.GenID='010'  "
            strQry &= "Left outer join GenMst gdSzGrp On gdSzGrp.pGenRowID = Isnull(InPut.SizeID,ISNULL(Item.SizeGroupID, '')) "
            strQry &= "Left outer join GenMst GenP On Genp.pGenRowID = Item.ProdID And GenP.GenID ='035' "
            strQry &= "Where InPut.numVal1=1 And InPut.POMRPCostSheetID='" & strMRPCoshtSheetID & "' "
            'Input Material SQL Query

            'Output Material SQL Query
            strQry &= "          " & Chr(253) & "            "
            strQry &= "SELECT OutP.pRowID, OutP.LocID, OutP.POMRPCostSheetID,OutP.MaterialID, OutP.POMRPProcID,VOUT.REMQTY AS Quantity,OutP.Quantity As TQTY,Isnull(OutP.AddOnInfo,'') As AddOnInfo, "
            strQry &= " OutP.recDirty,OutP.recEnable, OutP.recUser, OutP.recDt, OutP.recAddUser, OutP.recAddDt,Isnull(ItmColor.MainDescr,'') As ColorDS,Isnull(OutP.ColorID,'') As ColorID,Isnull(OutP.SizeID,ISNULL(Item.SizeGroupID, '')) As SizeID,ISNULL(gdSzGrp.MainDescr,'') As SizeDS, "
            strQry &= " Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') As ItemDescr,Isnull(Item.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName,'' As ItemTypeID,'' As CategoryID,ISNULL(GenP.NumVal2,0) As IsColor,ISNULL(GenP.NumVal3,0) As IsSize "

            'strQry &= " IsNull(( Select Sum(IsNull(VPO_OUT.Qty,0)) from VPOOutputMaterialDtl VPO_OUT " & _
            '    " Inner Join VPOMRPRef Ref on Ref.pRowID=VPO_OUT.VPOMRPRefID " & _
            '    " Inner Join VPOHdr on VPOHdr.pRowID=Ref.VPOHdrID " & _
            '    " Where VPO_OUT.MRPOutputMaterialID=OutP.pRowID And VPOHdr.Status<>'50'  And VPO_OUT.pRowID<>OutP.pRowID " & _
            '    " ),0) As REMQTY "

            strQry &= "FROM  POMRPOutputMaterial OutP "
            strQry &= "Inner Join MRP_OUTMATERIAL VOUT on VOUT.MRP_MATROWID=OutP.pRowID "
            strQry &= "Left Join ItemMst Item on Item.pRowID=OutP.MaterialID "
            strQry &= "Left Join GenMst CUnit On CUnit.pGenRowID=Item.UnitID And CUnit.GenID='050' "
            strQry &= "Left Join GenMst ItmColor On ItmColor.pGenRowID=Isnull(OutP.ColorID,'') And ItmColor.GenID='010'  "
            strQry &= "Left outer join GenMst gdSzGrp On gdSzGrp.pGenRowID = Isnull(OutP.SizeID,ISNULL(Item.SizeGroupID, '')) "
            strQry &= "Left outer join GenMst GenP On Genp.pGenRowID = Item.ProdID And GenP.GenID ='035' "
            strQry &= "Where  OutP.POMRPCostSheetID='" & strMRPCoshtSheetID & "' "

            'Output Material SQL Query


            dsMRP = CommonFxn.GetData(strQry)
            If dsMRP.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------  By Deepak
            strValue = "" & Trim(dsMRP.Tables(0).Rows(0).Item("CSID")) & "|" 'MRP CostSheetID >> 0 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("CSID")) & "|" 'MRP CostSheetID Name >> 1 Index

            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("MRPHdrID")) & "|" 'MRP Ref ID >> 2 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("POItemDtlID")) & "|" 'MRP Ref Name >> 3 Index


            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("ActivityID")) & "|" 'PActivity ID >> 4 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("Activity")) & "| " 'PActivity Name >> 5 Index
            'strValue &= " & Replace(Replace(Replace(Replace(dsMRP.Tables(0).Rows(0).Item("AddOnInfo"), Chr(34), "\"""), "'", "&#039;"), Chr(10), ""), Chr(13), "\n") & "|" 'PActivity Add On Info >> 6 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("AddOnInfo")) & "|" 'AddOnInfo Name >> 6 Index


            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("ItemID")) & "|" 'ItemID ID >> 7 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("IntroCode")) & "|" 'ItemID ID >> 8 Index
            'strValue &= "" & Replace(Replace(Replace(Replace(dsMRP.Tables(0).Rows(0).Item("ItemDescr"), Chr(34), "\"""), "'", "&#039;"), Chr(10), ""), Chr(13), "\n") & "|" 'ItemDesc >> 8 Index

            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("ColorID")) & "|" 'Color ID >> 9 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("ColorName")) & "|" 'Color Name >> 10 Index

            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("SizeGroupID")) & "|" 'SizeGroup ID >> 11 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("SizeGroup")) & "|" 'SizeGroup Name >> 12 Index
            strValue &= "" & Val(dsMRP.Tables(0).Rows(0).Item("ProdQTy")) & "|" 'Qty Name >> 13 Index
            strValue &= "" & Trim(dsMRP.Tables(0).Rows(0).Item("ItemDescr")) & "|" 'ItemDescr Name >> 14 Index

            strValue &= "" & Val(dsMRP.Tables(0).Rows(0).Item("Rate")) & "|" 'Rate >> 15 Index
            strValue &= "" & Val(dsMRP.Tables(0).Rows(0).Item("Capacity")) & "|" 'Capacity >> 16 Index
            strValue &= "" & Val(dsMRP.Tables(0).Rows(0).Item("CapacityUnit")) & "|" 'Capacity Unit >> 17 Index
            strValue &= "" & Val(dsMRP.Tables(0).Rows(0).Item("PerUnitRate")) & "|" 'Per Unit Rate Count >> 18 Index
            strValue &= "" & Val(dsMRP.Tables(0).Rows(0).Item("ComponentValue")) & "|" 'ComponentValue >> 19 Index

            'Input Material Bind Index 20
            If dsMRP.Tables(1).Rows.Count > 0 Then
                For i = 0 To dsMRP.Tables(1).Rows.Count - 1
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("pRowID")) & "~" 'MRPInputMaterial ID Index 0
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("MaterialID")) & "~" 'Material ID Index 1
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("ItemDescr")) & "~" 'Item Descr Index 2
                    strValue &= "" & Val(dsMRP.Tables(1).Rows(i).Item("Quantity")) & "~" 'Item Descr Index 3
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("CUnitID")) & "~" 'Item Descr Index 4
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("CUnitName")) & "~" 'Item Descr Index 5
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("numVal1")) & "~" 'Item Descr Index 6
                    If Val(dsMRP.Tables(1).Rows(i).Item("numVal1")) > 0 Then
                        strValue &= "" & Trim(strPlaceID) & "~" 'Issue Place ID Index 7
                        strValue &= "" & Trim(strPlace) & "~" 'Issue Place Index 8
                    Else
                        strValue &= "" & Trim("") & "~" 'Issue Place ID Index 7
                        strValue &= "" & Trim("") & "~" 'Issue Place Index 8
                    End If
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("ItemTypeID")) & "~" 'ItemTypeID Index 9
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("CategoryID")) & "~" 'CategoryID Index 10
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("ColorID")) & "~" 'ColorID Index 11
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("ColorDS")) & "~" 'ColorDS Index 12
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("SizeID")) & "~" 'SizeID Index 13
                    strValue &= "" & Trim(dsMRP.Tables(1).Rows(i).Item("SizeDS")) & "~" 'SizeDS Index 14
                    strValue &= "" & Val("0") & "~" 'SizeDS Index 15
                    strValue &= "" & Trim("") & "~" 'VPOPROWID Index 16
                    strValue &= "" & Val("0") & "~" 'Issued Qty 17
                    strValue &= "" & Trim("") & "~" '18
                    strValue &= "" & Val(dsMRP.Tables(1).Rows(i).Item("Quantity")) & "~" 'Total Rem Qty Index 19
                    strValue &= "" & Val(dsMRP.Tables(1).Rows(i).Item("TQTY")) & "~" 'Total Qty Index 20
                    strValue &= "" & Val(dsMRP.Tables(1).Rows(i).Item("IsColor")) & "~" 'IsColor Index 21
                    strValue &= "" & Val(dsMRP.Tables(1).Rows(i).Item("IsSize")) & "~" 'IsSize Index 22
                    strValue &= "" & Val(dsMRP.Tables(1).Rows(i).Item("MatWidth")) & "~" 'MatWidth Index 23
                    strValue &= ")("
                Next

            End If
            strValue &= "|"
            'Input Material Bind Index 20


            'Output Material Bind Index 21
            If dsMRP.Tables(2).Rows.Count > 0 Then
                For i = 0 To dsMRP.Tables(2).Rows.Count - 1
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("pRowID")) & "~" 'MRPInputMaterial ID Index 0
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("MaterialID")) & "~" 'Material ID Index 1
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("ItemDescr")) & "~" 'Item Descr Index 2
                    strValue &= "" & Val(dsMRP.Tables(2).Rows(i).Item("Quantity")) & "~" 'Item Descr Index 3
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("CUnitID")) & "~" 'Item Descr Index 4
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("CUnitName")) & "~" 'Item Descr Index 5
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("AddOnInfo")) & "~" 'Item Descr Index 6
                    strValue &= "" & Trim(strPlaceID) & "~" 'Delv Place ID Index 7
                    strValue &= "" & Trim(strPlace) & "~" 'Delv Place Index 8
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("ItemTypeID")) & "~" 'ItemTypeID Index 9
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("CategoryID")) & "~" 'CategoryID Index 10
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("ColorID")) & "~" 'ColorID Index 11
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("ColorDS")) & "~" 'ColorDS Index 12
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("SizeID")) & "~" 'SizeID Index 13
                    strValue &= "" & Trim(dsMRP.Tables(2).Rows(i).Item("SizeDS")) & "~" 'SizeDS Index 14
                    strValue &= "" & Val("0") & "~" 'ISGSM Index 15
                    strValue &= "" & Val("0") & "~" 'GSMValue Index 16
                    strValue &= "" & Val("0") & "~" 'RecQty Index 17
                    strValue &= "" & Trim("") & "~" 'VPOPRowID Index 18
                    strValue &= "" & Val(dsMRP.Tables(2).Rows(i).Item("Quantity")) & "~" 'Total Rem Qty Index 19
                    strValue &= "" & Val(dsMRP.Tables(2).Rows(i).Item("TQTY")) & "~" 'Total Qty Index 20
                    strValue &= "" & Val(dsMRP.Tables(2).Rows(i).Item("IsColor")) & "~" 'IsColor Index 21
                    strValue &= "" & Val(dsMRP.Tables(2).Rows(i).Item("IsSize")) & "~" 'IsSize Index 22
                    strValue &= ")("
                Next

            End If
            strValue &= "|"

            'Output Material Bind Index 21



            ' -------------------------------------------------------------------------  By Deepak

            Return strValue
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

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMaterialDetail(ByVal strMaterialCode As String, ByVal strCUnitID As String) As String
            Dim strItemString, strQry As String
            Dim dsItem As DataSet
            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Trim(strMaterialCode) = "" Then Return ""

            strQry = "Select pRowID,CategoryID,CategoryDs,Isnull(PurchUnitID,'') As PurchUnitID,Isnull(PurchUnitID2,'') As PurchUnitID2,numVal1,numVal2,numVal3,numVal4,Isnull(RMaterialID,'') As RMaterialID,Isnull(ItemDescr,'') As MaterialName,Isnull((Select dbo.GetMaterialRate(pRowID,Getdate())),0) As Rate,  "
            strQry &= " Isnull(ItemNo,'') As MaterialNo,Isnull((Select Top 1 MainDescr from GenMst Where GenID='050' And pGenRowID='" & strCUnitID & "'),'') As 'CUnitName' "
            strQry &= " from vwMaterialMst "
            strQry &= " Where recEnable=1 And pRowID='" & strMaterialCode & "' "
            dsItem = CommonFxn.GetData(strQry)
            If IsNothing(dsItem) OrElse dsItem.Tables.Count < 1 Then Return ""

            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("pRowID")) '0 Index For MaterialID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("MaterialName")) '1 Material Name
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("MaterialNo")) '2 Material No
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal1")) '3 Index for Color Applicable
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal2")) '4 Index for size Applicable
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal4")) '5 Index form ExpireDate
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID")) '6 Index for Consumation Unit
            strItemString &= "|" & IIf(Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID2")) <> "", Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID2")), Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID"))) '7 Index for Purchase Unit
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Rate")) '8 Index for Rate Price
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CUnitName")) '9 Index for Consumation Unit Name

            Return strItemString
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function VPODateHTML(ByVal i As Integer, ByVal sDate As String, ByVal sProwID As String) As String
            Dim sHTML As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            sHTML = FrontObject.GetC1DateTextHTML("txtDelvDate_" & i & "", "hdDelvDate_" & i & "", sDate, intDtFormat, sProwID.Length < 2, False)
            Return sHTML
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMRPRefDetails(ByVal strMRPRefID As String) As String
            Dim strQry, strValue As String
            Dim dsMRP As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            If Trim(strMRPRefID) = "" Then Return ""

            strQry = "Select MRPHDR.pRowID as MRPID,MRPCS.pRowID,MRPCS.AddOnInfo,Isnull(MRPCS.TotalConsumptionQty,0) As TotalConsumptionQty,Isnull(MRPCS.TotalRMaterialQty,0) As TotalRMaterialQty,Isnull(MRPCS.Rate,0) As Rate,MRPCS.recAddDt from POMRPCostSheet MRPCS " & _
                " Inner Join POMRPHDR MRPHDR on MRPHDR.pRowID=MRPCS.POMRPHdrID Where MRPCS.recEnable=1 And MRPHDR.recEnable=1 And MRPCS.pRowId = '" & strMRPRefID & "'"
            dsMRP = CommonFxn.GetData(strQry)
            If dsMRP.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------  By Deepak
            strValue = Trim(dsMRP.Tables(0).Rows(0).Item("pRowID")) 'MRPCostSheetID
            strValue &= "|" & Trim(dsMRP.Tables(0).Rows(0).Item("MRPID")) 'MRPNo
            strValue &= "|" & Trim(dsMRP.Tables(0).Rows(0).Item("AddOnInfo")) 'MRP Add On Info
            strValue &= "|" & Val(dsMRP.Tables(0).Rows(0).Item("TotalConsumptionQty")) 'MRP Consumation Qty
            strValue &= "|" & Val(dsMRP.Tables(0).Rows(0).Item("Rate")) 'MRP Consumation Qty
            strValue &= "|" & CommonFxn.DateCheck.DateToString(dsMRP.Tables(0).Rows(0).Item("recAddDt"), intDtFormat) 'MRP Add Date
            ' -------------------------------------------------------------------------  By Deepak
            Return strValue
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetNewMataterial_Detail(ByVal strItemCode As String, ByVal iType As Integer) As String
            Dim strItemString, strQry, sRWString As String
            Dim dsItem As DataSet
            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Trim(strItemCode) = "" Then Return ""


            If iType > 0 Then
                strQry = "          " & Chr(253) & "            "
                strQry = " Select "
                strQry &= " 0 As IsSelected,'' As Row_ID,RW.RMaterialID AS RMat_ID,Isnull(RMst.ItemDescr,'') As RMat_Name,Isnull(RMst.ItemNo,'') As RMat_No, "
                strQry &= " Isnull(RMst.CategoryID,'') As RMat_CatID,Isnull(RMst.CategoryDS,'') As RMat_CatDS,Isnull(RMst.Numval1,0) As IsColor,Isnull(RMst.Numval2,0) As IsWidth, "
                strQry &= " '' As RMat_ColorID,'' As RMat_ColorDs,'' As RMat_Width,Isnull(RMst.PurchUnitID,'') As RMat_CUnitID,Isnull(RMst.PurchUnitID2,'') As RMat_PUnitID, "
                strQry &= " Isnull(IsPercent,0) AS QtyCalType,Isnull(WastePage,0) As QtyCalValue,Isnull(Qty,0) as TQty,0 As IssueQty,'' As IssuePlaceID,'' As IssuePlaceDS,'' As IssueDate,Isnull(RMst.ItemTypeID,'') As Mat_TypeID  "
                strQry &= " from Material_RawMaterial RW "
                strQry &= " Left Join vwMaterialMst RMst on RMst.pRowID=RW.RMaterialID "
                strQry &= " Where RW.MaterialID='" & strItemCode & "' And RW.recEnable=1 "
            Else
                strQry = "Select Mst.pRowID,Mst.CategoryID,Mst.CategoryDs,Isnull(Mst.PurchUnitID,'') As PurchUnitID,Isnull(Mst.PurchUnitID2,'') As PurchUnitID2,Mst.numVal1,Mst.numVal2,Mst.numVal3,Mst.numVal4,Isnull(Mst.numVal5,0) As numVal5,Isnull(RMaterialID,'') As RMaterialID,Mst.ItemDescr,Isnull((Select dbo.GetMaterialRate(Mst.pRowID,Getdate())),0) As Rate,Isnull(GenMst.MainDescr,'') As CUnitName,Isnull(Mst.ItemTypeID,'') As Mat_TypeID from vwMaterialMst Mst"
                strQry &= " Left Join GenMst on GenMst.pGenRowID=Mst.PurchUnitID And GenMst.GenID='050' "
                strQry &= " Where Mst.recEnable=1 And Mst.pRowID='" & strItemCode & "' "
            End If

            dsItem = CommonFxn.GetData(strQry)
            If IsNothing(dsItem) OrElse dsItem.Tables.Count < 1 Then Return ""


            If iType = 0 Then

                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("pRowID")) '0 Index For RowID
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CategoryID")) '1 Index for Cat ID
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CategoryDs")) '2 Index for CatName
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID")) '3 Index for Consumation Unit
                strItemString &= "|" & IIf(Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID2")) <> "", Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID2")), Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID"))) '4 Index for Purchase Unit
                strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal1")) '5 Index for Color Applicable
                strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal2")) '6 Index for size Applicable
                strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal4")) '7 Index form ExpireDate
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("RMaterialID")) '8 Index for Base Material
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Rate")) '9 Index for Rate Price
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr")) '10 Base Material Name
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CUnitName")) '11 CUnit Name
                strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Mat_TypeID")) '12 Mat_TypeID
                strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal5")) '13 Is GSM Applicable
            Else

                sRWString = ""

                For R = 0 To dsItem.Tables(0).Rows.Count - 1
                    If sRWString <> "" Then sRWString &= "|"
                    sRWString &= Val(dsItem.Tables(0).Rows(R).Item("IsSelected")) '0
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("Row_ID")) '1
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_ID")) '2
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_Name")) '3
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_No")) '4
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_CatID")) '5
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_CatDS")) '6
                    sRWString &= "~" & Val(dsItem.Tables(0).Rows(R).Item("IsColor")) '7
                    sRWString &= "~" & Val(dsItem.Tables(0).Rows(R).Item("IsWidth")) '8
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_ColorID")) '9
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_ColorDs")) '10
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_Width")) '11
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_CUnitID")) '12
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("RMat_PUnitID")) '13
                    sRWString &= "~" & Val(dsItem.Tables(0).Rows(R).Item("QtyCalType")) '14
                    sRWString &= "~" & Val(dsItem.Tables(0).Rows(R).Item("QtyCalValue")) '15
                    sRWString &= "~" & Val(dsItem.Tables(0).Rows(R).Item("TQty")) '16
                    sRWString &= "~" & Val(dsItem.Tables(0).Rows(R).Item("IssueQty")) '17
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("IssuePlaceID")) '18
                    sRWString &= "~" & Trim(dsItem.Tables(0).Rows(R).Item("IssuePlaceDS")) '19
                    sRWString &= "~" & "" '20
                    sRWString &= "~0" & "" '21
                    sRWString &= "~" & "" '21
                Next



                strItemString = sRWString
            End If

            Return strItemString
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetRawMaterialDetail(ByVal strMaterialCode As String, ByVal iType As Integer) As String
            Dim strItemString, strQry As String
            Dim dsItem As DataSet
            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Trim(strMaterialCode) = "" Then Return ""

            strQry = "Select '' As RowID,pRowID As Mat_ID,CategoryID,CategoryDs,Isnull(PurchUnitID,'') As CUnitID,Isnull(PurchUnitID2,'') As PUnitID2,numVal1 As IsColor,numVal2 As IsWidth,numVal3,numVal4,Isnull(ItemDescr,'') As MaterialName,  "
            strQry &= " Isnull(ItemNo,'') As MaterialNo,0 As QtyCalType,1 As QtyCalValue,0 As TQty,0 As IssueQty,'' As ColorDs,'' As ColorID,'' As Width,1 As Iselected "
            strQry &= " from vwMaterialMst "
            strQry &= " Where recEnable=1 And pRowID='" & strMaterialCode & "' "

            strQry &= "          " & Chr(253) & "            "


            dsItem = CommonFxn.GetData(strQry)
            If IsNothing(dsItem) OrElse dsItem.Tables.Count < 1 Then Return ""

            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("RowID")) '0 Index For MaterialID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Mat_ID")) '1 Material ID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("MaterialName")) '2 Material Name
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("MaterialNo")) '3 Material No
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CategoryID")) '4 CategoryID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CategoryDs")) '5 CategoryDs

            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("IsColor")) '6 Index for Color Applicable
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("IsWidth")) '7 Index for size Applicable

            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("ColorID")) '8 Index for size Applicable
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("ColorDs")) '9 Index for size Applicable
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Width")) '10 Index for size Applicable


            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CUnitID")) '11 Index for Consumation Unit
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("PUnitID2")) '12 Index for Consumation Unit

            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("QtyCalType")) '13 Index form ExpireDate
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("QtyCalValue")) '14 Index form ExpireDate
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("TQty")) '15 Index form ExpireDate
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("IssueQty")) '16 Index form ExpireDate
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("Iselected")) '17 Index form ExpireDate

            Return strItemString
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMRPRef_11(ByVal strMRPCoshtSheetID As String) As String
            Dim strQry, strValue, sRW_String, sRW_PR_String, sMRPString As String
            Dim RW_PR_DR() As DataRow
            Dim dsMRP As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = "" : sRW_PR_String = "" : sMRPString = ""
            If Trim(strMRPCoshtSheetID) = "" Then Return ""
            strQry = "Select (t.ORderQty1 - ISNULL(t.ARefQty,0)) As ORderQty, * From ("
            strQry &= "Select MRP.pRowID As MRP_RowID, "
            strQry &= "MRPCS.pRowID As CS_RowID,MRP.POItemDtlID,MRPCS.MaterialID As CS_MatID,Isnull(MRPCS.CUnitID,'') As Mat_CUnitID,Isnull(Mat.CategoryID,'') AS Mat_CatID,Isnull(Mat.CategoryDs,'') AS Mat_CatDS,Isnull(Mat.ItemDescr,'') As Mat_Name,Isnull(Mat.ItemNo,'') As Mat_No,Isnull(MRPCS.ColorID,'') As Mat_ColorID,Isnull(MatColor.MainDescr,'') As Mat_ColorDS,Isnull(MRPCS.MaterialWidth,'') As Mat_Width,Mat.NumVal1 As IsColor,Mat.NumVal2 As IsWidth," & _
                " Isnull(TotalConsumptionQty,0) As ORderQty1, "

            strQry &= "(Select Sum(Isnull(VRef.ActualRefQty,Isnull(VRef.materialQty,0))) from VPOMRPRef VRef Inner Join VPOItemDtl VDTL on VDTL.pRowID=VRef.VPOItemDtlID " & _
               " Inner Join VPOHdr VHDR  on VHDR.pRowID=VDTL.VPOHdrID " & _
               " Where VHDR.VPOTypeID='11' And VRef.MRPCostsheetID=MRPCS.pRowID And VRef.recEnable=1 And VDTL.recEnable=1) As ARefQty "

            strQry &= "From POMRPCostSheet MRPCS "
            strQry &= "Left Join vwMaterialMst Mat on  Mat.pRowID=MRPCS.MaterialID   "
            strQry &= "Left Join GenMst MatColor On MatColor.pGenRowID=MRPCS.ColorID And MatColor.GenID='010' "
            strQry &= "Left Join POMRPHdr MRP on MRP.pRowID=MRPCS.POMRPHdrID "
            strQry &= " Where MRPCS.pRowID='" & strMRPCoshtSheetID & "' "
            strQry &= ") t"

            strQry &= "          " & Chr(253) & "            "
            strQry &= "Select "
            strQry &= "MRPRM.pRowID As RM_RowID,MRP.POItemDtlID,'' As RowID,1 As IsSelected,Isnull(RMat.CategoryID,'') AS RMat_CatID,Isnull(RMat.CategoryDs,'') AS RMat_CatDS, "
            strQry &= "MRPRM.RMaterialID As RM_ID,Isnull(RMat.ItemDescr,'') As RMat_Name,Isnull(RMat.ItemNo,'') As RMat_No,RMat.Numval1 As IsColor,RMat.Numval2 As IsWidth, "
            strQry &= "Isnull(MRPRM.ColorID,'') As RMat_ColorID,Isnull(RMatColor.MainDescr,'') As RMat_ColorDS,Isnull(MRPRM.CUnitID,'') As RMAt_CUnitID,Isnull(RMat.PurchUnitID2,'') As RMAt_PUnitID, "
            strQry &= "Isnull(MRPRM.Width,'') As RMat_Width,Isnull(MRPRM.ReqTotalQty,0) As RMat_ReqTotalQty,Isnull(MRPRM.QtyCalType,0) As QtyCalType,Isnull(MRPRM.QtyCal,0) As QtyCal,Isnull(MRPRM.Qty,0) As Qty "
            strQry &= "From POMRPRawMaterial MRPRM "
            strQry &= "Left Join vwMaterialMst RMat on  RMat.pRowID=MRPRM.RMaterialID "
            strQry &= "Left Join GenMst RMatColor On RMatColor.pGenRowID=MRPRM.ColorID And RMatColor.GenID='010' "
            strQry &= "Inner Join POMRPCostSheet MRPCS on MRPCS.pRowID=MRPRM.POMRPCSID "
            strQry &= "Left Join POMRPHdr MRP on MRP.pRowID=MRPCS.POMRPHdrID "
            strQry &= " Where MRPRM.POMRPCSID='" & strMRPCoshtSheetID & "' And MRPRM.RecEnable=1 "

            strQry &= "          " & Chr(253) & "            "

            strQry &= "Select 1 As IsSelected,'' As RowID,"
            strQry &= "MRPPR.ProcessID As PR_ProcessID,MRPPR.POMRPRMID As RM_RowID,ISNULL(Process.MainDescr,'') As PR_ProcessName,Isnull(MRPPR.AddOnInfo,'') As PR_AddOn,Isnull(MRPPR.Rate,0) As PR_Rate,Isnull(MRPPR.WastePage,0) As PR_Waste "
            strQry &= "from POMRPProcActivity MRPPR "
            strQry &= "Left Join GenMst Process On Process.pGenRowID = MRPPR.ProcessID And Process.GenID = '045' And Process.numVal3 = 8 "
            strQry &= " Where MRPPR.POMRPCSID='" & strMRPCoshtSheetID & "' And MRPPR.RecEnable=1 "


            dsMRP = CommonFxn.GetData(strQry)
            If dsMRP.Tables(0).Rows.Count < 1 Then Return ""
            sRW_String = ""
            If dsMRP.Tables.Count > 1 Then
                sRW_String = ""
                For RW = 0 To dsMRP.Tables(1).Rows.Count - 1
                    sRW_PR_String = ""
                    RW_PR_DR = dsMRP.Tables(2).Select("RM_RowID='" & Trim(dsMRP.Tables(1).Rows(RW).Item("RM_RowID")) & "'")
                    For PR = 0 To RW_PR_DR.Length - 1
                        If sRW_PR_String <> "" Then sRW_PR_String &= "!"
                        sRW_PR_String &= Val(RW_PR_DR(PR).Item("IsSelected")) '0
                        sRW_PR_String &= "^" & Trim(RW_PR_DR(PR).Item("RowID")) '1
                        sRW_PR_String &= "^" & Trim(RW_PR_DR(PR).Item("PR_ProcessID")) '2
                        sRW_PR_String &= "^" & Trim(RW_PR_DR(PR).Item("PR_ProcessName")) '3
                        sRW_PR_String &= "^" & Trim(RW_PR_DR(PR).Item("PR_AddOn")) '4
                        sRW_PR_String &= "^" & Val(RW_PR_DR(PR).Item("PR_Rate")) '5
                        sRW_PR_String &= "^" & Val(RW_PR_DR(PR).Item("PR_Waste")) '6
                        sRW_PR_String &= "^0" '7
                        sRW_PR_String &= "^" & Val(RW_PR_DR(PR).Item("PR_Rate")) '8
                        sRW_PR_String &= "^" & Val(RW_PR_DR(PR).Item("PR_Waste")) '9
                    Next


                    If sRW_String <> "" Then sRW_String &= "|"
                    sRW_String &= Val(dsMRP.Tables(1).Rows(RW).Item("IsSelected")) '0
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RowID")) '1
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RM_ID")) '2
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMat_Name")) '3
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMat_No")) '4
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMat_CatID")) '5
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMat_CatDS")) '6
                    sRW_String &= "~" & Val(dsMRP.Tables(1).Rows(RW).Item("IsColor")) '7
                    sRW_String &= "~" & Val(dsMRP.Tables(1).Rows(RW).Item("IsWidth")) '8
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMat_ColorID")) '9
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMat_ColorDS")) '10
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMat_Width")) '11
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMAt_CUnitID")) '12
                    sRW_String &= "~" & Trim(dsMRP.Tables(1).Rows(RW).Item("RMAt_PUnitID")) '13
                    sRW_String &= "~" & Val(dsMRP.Tables(1).Rows(RW).Item("QtyCalType")) '14 QtyCalType
                    sRW_String &= "~" & Val(dsMRP.Tables(1).Rows(RW).Item("QtyCal")) '15 QtyCalValue
                    sRW_String &= "~" & Val(dsMRP.Tables(1).Rows(RW).Item("Qty")) '16
                    sRW_String &= "~" & Val(dsMRP.Tables(1).Rows(RW).Item("RMat_ReqTotalQty")) '17
                    sRW_String &= "~" '18
                    sRW_String &= "~" '19
                    sRW_String &= "~" '20
                    sRW_String &= "~0" '21
                    sRW_String &= "~0" '22
                    sRW_String &= "~" & sRW_PR_String '23



                Next
            End If
            sMRPString = ""
            sMRPString &= "~" & Trim(dsMRP.Tables(0).Rows(0).Item("CS_RowID"))
            sMRPString &= "~" & Trim(dsMRP.Tables(0).Rows(0).Item("MRP_RowID"))
            sMRPString &= "~~" & Val(dsMRP.Tables(0).Rows(0).Item("ORderQty"))
            sMRPString &= "~" & Trim(dsMRP.Tables(0).Rows(0).Item("POItemDtlID"))
            sMRPString &= "~" & Val(dsMRP.Tables(0).Rows(0).Item("ORderQty"))

            strValue = Trim(dsMRP.Tables(0).Rows(0).Item("CS_MatID")) 'MatID 0
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_Name")) 'Mat_Name 1
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_No")) 'Mat_Name 2
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_CatID")) 'CatID 3
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_CatDS")) 'CatName 4
            strValue &= "[!!]" & Val(dsMRP.Tables(0).Rows(0).Item("IsColor")) 'RMat_IsColor 5
            strValue &= "[!!]" & Val(dsMRP.Tables(0).Rows(0).Item("IsWidth")) 'RMat_IsWidth 6
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_ColorID")) 'RMat_ColorID 7
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_ColorDS")) 'RMat_ColorDs 8
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_Width")) 'RMat_Width 9
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_CUnitID")) 'CUnitID 10
            strValue &= "[!!]" & Trim(dsMRP.Tables(0).Rows(0).Item("Mat_CUnitID")) 'CUnitID 11
            strValue &= "[!!]" & Val(dsMRP.Tables(0).Rows(0).Item("ORderQty")) 'PUnitID 12
            strValue &= "[!!]" & sRW_String 'RW String
            strValue &= "[!!]" & sMRPString 'MRP String
            ' -------------------------------------------------------------------------  By Deepak

            Return strValue
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMatPrice(ByVal sMatID As String, ByVal sTraxDate As String) As String
            strQry = "Select dbo.GetMaterialRate('" & sMatID & "'," & IIf(Trim(sTraxDate) <> "", CommonFxn.DateCheck.GetStr2DateToSave(sTraxDate), "GetDate()") & ") As MatRate "
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Return "0"
            If DataSet.Tables(0).Rows.Count < 1 Then Return "0"
            GetMatPrice = DataSet.Tables(0).Rows(0).Item("MatRate")
        End Function
#End Region

#Region " Load Data "

        Private Function LoadDefaultTermAndCondition() As Boolean
            strQry = "Select '' As Row_ID,'' As VPOHdr_ID,Gen.pGenRowID As TaxHeadID,Isnull(MainDescr,'') As TaxHeadName, Isnull(Gen.numVal4,0) As SeqNo,"
            strQry &= "Isnull(Gen.numVal1,0) As TaxFormulaType,Isnull(Gen.numVal2,0) As TaxFormulaValue,0 As TaxCalculateValue,1 As recEnable,1 As recDirty "
            strQry &= "from GenMst Gen Where Gen.GenID='115' And Gen.numVal3=1 Order By Isnull(Gen.numVal4,0)"

            strQry &= "          " & Chr(253) & "            "

            strQry &= "Select '' As Row_ID,pGenRowID As TermACond_ID,Isnull(numVal4,0) As SeqNo,'' As VPOHdr_ID,Isnull(MainDescr,'') As SName, "
            strQry &= "Isnull(chrVal1,'') As Descripation,Isnull(Numval1,0) As IsDefault,1 As recEnable,1 As recDirty "
            strQry &= "from GenMst Where GenID='155' And Numval1=1 Order By Isnull(numVal4,0) "
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Return False
            If DataSet.Tables.Count < 2 Then Return False
            dt_TaxCalculation = DataSet.Tables(0)
            dt_TermsAndConditions = DataSet.Tables(1)
            Return True
        End Function

        Private Function LoadCommonObject() As Boolean
            If Not IsPostBack Then
                FrontObject.FillCompany(cboCompany)
                FrontObject.FillGenDef(cboCurrency, "180", "MainDescr + Case Abbrv When '' Then '' Else ' ('+ Abbrv +')' End", "", "[Not Selected]")
                FrontObject.FillGenDef(cboPaymentTerm, "170", "", "", "[Not Selected]")
            End If

            Return True
        End Function

        Private Function LoadDataTables(ByVal pRowID As String) As Boolean
            strQry = "Select VPo.pRowID,VPo.LocID,VPo.VPOTypeID,VPo.IIVPoNo,VPo.VPOSrNo,VPo.VPODate,VPo.CompanyID,Isnull(VPo.VendorID,'') As VendorID,isnull(VPo.VendorContact,'') As VendorContact,Isnull(VPo.CurrencyID,'') As CurrencyID," & _
            "VPo.DelvDate,VPo.DelvPlace,Isnull(DPlace.MainDescr,'') As DPlace,Isnull(VPo.PActivity,'') As PActivity,VPo.Status,Vpo.VPORemark,DateAdd(ss," & CommonFxn.User.TimeDiff & ",VPo.recDt) recDt,DateAdd(ss," & CommonFxn.User.TimeDiff & ",VPo.recAddDt) recAddDt,ISNULL(Addum.UserName,'') As recAddUserName, ISNULL(um.UserName,'') As recUserName,VPo.CancelID,VPo.CancelReason, " & _
            " Isnull(Activity.MainDescr,'') As Activity,(Select Count(*) from Enclosures e1 Where e1.ContextType = '87' And e1.ContextID = VPo.pRowID) As EnclCount, "
            strQry &= "  Isnull(VPo.ItemID,'') As ItemID,Isnull(LTRIM(RTRIM(Style.ItemDescr)),'') As ItemDescr,Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),'') As IntroCode,Isnull(Color.MainDescr,'') As ColorName,Isnull(Size.MainDescr,'') As SizeGroup,Isnull(VPo.ItemColorID,'') As ItemColorID,Isnull(VPo.ItemSizeGroupID,'') As ItemSizeGroupID,Isnull(VPo.MRPRefCostSheetID,'') As MRPRefCostSheetID,Isnull(VPo.ItemAddOnInfo,'') As ItemAddOnInfo, "
            strQry &= " Isnull(PaymentTermID,'') As PaymentTermID,IsNull(VPO_TotalAmt,0) As VPO_TotalAmt,IsNull(VPO_TotalTax,0) As VPO_TotalTax, "
            strQry &= " IsNull(IsAdvPayment,0) As IsAdvPayment,IsNull(AdvPayment_ID,'') As AdvPayment_ID,IsNull(AdvPayment_No,'') As AdvPayment_No, "
            strQry &= " AdvPayment_Date,IsNull(AdvPayment_Amt,0) As AdvPayment_Amt,IsNull(AdvPayment_Remark,'') As AdvPayment_Remark,Isnull(AdvPayment_Name,'') As AdvPayment_Name, "
            strQry &= IIf(strVPOTypeID = "36", "Ven.MainDescr As Vendor ", "Ven.DisplayName As Vendor ")
            strQry &= " ,Isnull(ApprovalStatus,0) As ApprovalStatus from VPOHdr VPo "

            strQry &= IIf(strVPOTypeID = "36", " Left JOIN GenMst Ven On Ven.pGenRowID = VPO.VendorID And Ven.GenID='445' And numVal3=1", " Left JOIN AssoHeader Ven On Ven.pRowID = VPO.VendorID")

            strQry &= " Left Join GenMst DPlace On DPlace.pGenRowID = VPo.DelvPlace And DPlace.GenID='445' "
            strQry &= " Left Join GenMst Activity On Activity.pGenRowID = Isnull(VPo.PActivity,'') And Activity.numVal3=3 And Activity.GenID='045' "
            strQry &= " Left Join UserMaster um On um.pUserID = VPo.recUser "
            strQry &= " Left Join UserMaster Addum On Addum.pUserID = VPo.recAddUser "
            strQry &= " Left Join ItemMst Style on Style.pRowID=VPo.ItemID " 'VPOHdr To ItemMst
            strQry &= " Left Join GenMst Color On Color.pGenRowID=VPo.ItemColorID And Color.GenID='010'  " 'POItemDtl To For Color
            strQry &= " Left Join GenMst Size On Size.pGenRowID=VPo.ItemSizeGroupID And Size.GenID='025'  " 'POItemDtl To For Size Group
            strQry &= " Where VPo.pRowID = '" & pRowID & "' And VPo.recEnable=1 "


            strQry &= "          " & Chr(253) & "            "

            'MRP Ref SQL Query
            strQry &= "Select MRPHDR.POItemDtlID As POItemDtlID,MRPRef.pRowID,MRPRef.VPOHDRID,MRPRef.MRPCOSTSheetID As MRPCostSheetID,MRPRef.recEnable,MRPRef.recDirty,Isnull(MRPRef.AddOnInfo,'') As 'AddOnInfo',Isnull(MRPRef.SeqNo,0) As SeqNo,1 As IsSelected "
            strQry &= " ,Isnull(CS.ComponentID,'') As ActivityID,Isnull(Activity.MainDescr,'') As Activity,CS.POMRPHdrID, "
            strQry &= " PODtl.pRowID As POItemDtlID,PODtl.ItemID,PODtl.OrderQty,PODtl.QCQty,PODtl.ProdQTy,Isnull(LTRIM(RTRIM(Style.ItemDescr)),'') As ItemDescr,Isnull(Left(Style.ItemNo,2) + Convert(varchar,Convert(int,Substring(Style.ItemNo,3,8))),'') As IntroCode,'' As Input,'' As Output " 'POItemDtl And POItemHdr

            'Color And Size Group
            strQry &= " ,Isnull(Color.MainDescr,'') As ColorName,Isnull(PODtl.ColorID,'') As ColorID,Isnull(Size.MainDescr,'') As SizeGroup,Isnull(PODHdr.SizeGroupID,'') As SizeGroupID, "
            'Color And Size Group

            strQry &= "Isnull(MRPRef.Rate,0) As Rate,Isnull(MRPRef.NumVal1_Capacity,0) As NumVal1_Capacity,Isnull(MRPRef.ComponentFormula,0) As ComponentFormula,Isnull(MRPRef.Consumption,0) As Consumption,"
            strQry &= "Isnull(MRPRef.ComponentValue,0) As ComponentValue,Isnull(JWO_MRPRate,0) As  JWO_MRPRate,Isnull(JWO_MRPCapacity,0) As JWO_MRPCapacity "

            strQry &= " from VPOMRPRef MRPRef "
            strQry &= " Left Join  POMRPCOSTSheet CS on CS.pRowID=MRPRef.MRPCostSheetID "

            strQry &= " Inner Join POMRPHdr MRPHDR on CS.POMRPHdrID=MRPHDR.pRowID " 'MRPHDR To MRPCostSheet

            strQry &= " Left Join POItemDtl PODtl on PODtl.pRowID=MRPHDR.POItemDtlID " 'POMRPHdr To POItemDtl

            strQry &= " Left Join POItemHdr PODHdr on PODHdr.pRowID=PODtl.POItemHdrID " 'POItemDtl To POItemHdr
            strQry &= " Left Join ItemMst Style on Style.pRowID=PODtl.ItemID " 'POItemDtl To ItemMst

            strQry &= " Left Join GenMst Color On Color.pGenRowID=PODtl.ColorID And Color.GenID='010'  " 'POItemDtl To For Color

            strQry &= " Left Join GenMst Size On Size.pGenRowID=PODHdr.SizeGroupID And Size.GenID='025'  " 'POItemDtl To For Size Group

            strQry &= " Left Join GenMst Activity on Activity.pGenRowID=CS.ComponentID And Activity.GenID = '045' And Activity.numVal3 = 3 " 'MRPCostSheet To GenMst From Activity
            strQry &= "Where Isnull(MRPRef.VPOHdrID,'')='" & pRowID & "' And CS.ComponentType=2 Order By Isnull(MRPRef.SeqNo,0) "
            'MRP Ref SQL Query

            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                'MRP Input Material Detail
                strQry &= "          " & Chr(253) & "            "
                strQry &= "Select 0 As SeqNo,InPut.pRowID As VPOOutputpRowID,InPut.VPOMRPRefID,InPut.MRPInputMaterialID,InPut.MaterialID,InPut.Qty,Isnull(InPut.AddOnInfo,'') As AddOnInfo ,"
                strQry &= "InPut.recDirty,InPut.recEnable, InPut.recUser, InPut.recDt, InPut.recAddUser, InPut.recAddDt,InPut.numVal1,Isnull(Color.MainDescr,'') As ColorDS,Isnull(InPut.ColorID,'') As ColorID,Isnull(InPut.SizeID,'') As SizeID,'' As SizeDS, "
                strQry &= "Isnull(Item.ItemDescr,'') As ItemDescr,Isnull(Item.PurchUnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName,IsNull(InPut.IssueFrom,'') As IssuePlaceID,Isnull(Place.MainDescr,'') As IssuePlace,Item.ItemTypeID,Item.CategoryID, "
                strQry &= "(Select [dbo].[StockInHand](0,VHDR.CompanyID,'',IsNull(InPut.IssueFrom,''),InPut.MaterialID,Isnull(InPut.ColorID,''),(Case When Isnull(Item.Numval2,0)>0 Then Isnull(InPut.MatWidth,0) Else '' End),GetDate())) As StockQty, "
                strQry &= "Isnull((Select Sum(Isnull(CPDTL.Qty,0)) As IssuedQty from ChallanPODTL CPDTL "
                strQry &= "Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strQry &= "Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strQry &= "Inner Join VPOInputMaterialDtl VInp on VInp.pRowID=Isnull(CPDTL.VPOInputItemDTLID,'') "
                strQry &= "Where  CHdr.TrxType = " & IIf(strVPOTypeID = "31", "'24'", "'26'") & " And CHdr.Status='70' And VInp.pRowID=InPut.pRowID "
                strQry &= "),0) As IssuedQty, "

                strQry &= "IsNull(( Select Sum(IsNull(VPO_INP.Qty,0)) from VPOInputMaterialDtl VPO_INP  " & _
                    "Inner Join VPOMRPRef Ref on Ref.pRowID=VPO_INP.VPOMRPRefID " & _
                    "Inner Join VPOHdr on VPOHdr.pRowID=Ref.VPOHdrID  " & _
                    "Where VPO_INP.MRPInputMaterialID=InPut.MRPInputMaterialID And VPOHdr.Status<>'50' And VPO_INP.pRowID<>InPut.pRowID " & _
                    "),0) As REMQTY, "
                strQry &= "Isnull(MRPINP.Quantity,0) As TQTY, "
                strQry &= "Item.Numval1 As IsColor,Item.Numval2 As IsSize,Isnull(InPut.MatWidth,0) As MatWidth "
                strQry &= "from [VPOInputMaterialDtl] InPut "
                strQry &= " Inner join POMRPInputMaterial MRPINP on MRPINP.pRowID=InPut.MRPInputMaterialID "
                strQry &= " Inner join VPOMRPRef Ref on Ref.pRowID=InPut.VPOMRPRefID "
                strQry &= " Inner join VPOHdr VHDR on VHDR.pRowID=Ref.VPOHdrID "
                strQry &= " Left Join vwMaterialMst Item on Item.pRowID=InPut.MaterialID  "
                strQry &= " Left Join GenMst Color On Color.pGenRowID=InPut.ColorID And Color.GenID='010'  "
                strQry &= " Left Join GenMst CUnit On CUnit.pGenRowID=Item.PurchUnitID And CUnit.GenID='050' "
                strQry &= " Left Join GenMst Place On Place.pGenRowID = InPut.IssueFrom And Place.GenID='445' "
                strQry &= "Where  InPut.numVal1=0 And VHDR.pRowID in ('" & pRowID & "') "

                strQry &= " Union "

                strQry &= "Select 0 As SeqNo,InPut.pRowID As VPOOutputpRowID,InPut.VPOMRPRefID,InPut.MRPInputMaterialID,InPut.MaterialID,InPut.Qty,Isnull(InPut.AddOnInfo,'') As AddOnInfo , "
                strQry &= "InPut.recDirty,InPut.recEnable, InPut.recUser, InPut.recDt, InPut.recAddUser, InPut.recAddDt,InPut.numVal1,Isnull(Color.MainDescr,'') As ColorDS,Isnull(InPut.ColorID,'') As ColorID,Isnull(InPut.SizeID,'') As SizeID,Isnull(Size.MainDescr,'') As SizeDS, "
                strQry &= "Isnull(Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))),'') As ItemDescr,Isnull(Item.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName,IsNull(InPut.IssueFrom,'') As IssuePlaceID,Isnull(Place.MainDescr,'') As IssuePlace,'' As ItemTypeID,'' As CategoryID, "
                strQry &= "(Select [dbo].[StockInHand](1,VHDR.CompanyID,'',IsNull(InPut.IssueFrom,''),InPut.MaterialID,Isnull(InPut.ColorID,''),Isnull(Item.SizeGroupID,''),GetDate())) As StockQty, "
                strQry &= "Isnull((Select Sum(Isnull(CPDTL.Qty,0)) As IssuedQty from ChallanPODTL CPDTL "
                strQry &= "Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strQry &= "Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strQry &= "Inner Join VPOInputMaterialDtl VInp on VInp.pRowID=Isnull(CPDTL.VPOInputItemDTLID,'') "
                strQry &= "Where  CHdr.TrxType = " & IIf(strVPOTypeID = "31", "'24'", "'26'") & " And CHdr.Status='70' And VInp.pRowID=InPut.pRowID "
                strQry &= "),0) As IssuedQty, "

                strQry &= " IsNull(( Select Sum(IsNull(VPO_INP.Qty,0)) from VPOInputMaterialDtl VPO_INP  " & _
                    " Inner Join VPOMRPRef Ref on Ref.pRowID=VPO_INP.VPOMRPRefID " & _
                    " Inner Join VPOHdr on VPOHdr.pRowID=Ref.VPOHdrID  " & _
                    " Where VPO_INP.MRPInputMaterialID=InPut.MRPInputMaterialID And VPOHdr.Status<>'50' And VPO_INP.pRowID<>InPut.pRowID " & _
                    " ),0) As REMQTY, "
                strQry &= "Isnull(MRPINP.Quantity,0) As TQTY, "
                strQry &= "ISNULL(GenP.NumVal2,0) As IsColor,ISNULL(GenP.NumVal3,0) As IsSize,0 As MatWidth "

                strQry &= " From [VPOInputMaterialDtl] InPut "
                strQry &= " Inner join POMRPInputMaterial MRPINP on MRPINP.pRowID=InPut.MRPInputMaterialID "
                strQry &= " Inner join VPOMRPRef Ref on Ref.pRowID=InPut.VPOMRPRefID "
                strQry &= " Inner join VPOHdr VHDR on VHDR.pRowID=Ref.VPOHdrID "
                strQry &= " Left Join ItemMst Item on Item.pRowID=InPut.MaterialID "
                strQry &= " Left Join GenMst Color On Color.pGenRowID=InPut.ColorID And Color.GenID='010'  "
                strQry &= " Left Join GenMst Size On Size.pGenRowID=Item.SizeGroupID And Size.GenID='025'  "
                strQry &= " Left Join GenMst CUnit On CUnit.pGenRowID=Isnull(Item.UnitID,'') And CUnit.GenID='050' "
                strQry &= " Left Join GenMst Place On Place.pGenRowID = InPut.IssueFrom And Place.GenID='445' "
                strQry &= " Left outer join GenMst GenP On Genp.pGenRowID = Item.ProdID And GenP.GenID ='035' "
                strQry &= " Where  InPut.numVal1=1 And  VHDR.pRowID in ('" & pRowID & "') "
                strQry &= ""
                strQry &= ""
                'MRP Input Material Detail

                'MRP Output Material Detail
                strQry &= "          " & Chr(253) & "            "
                strQry &= "Select 0 As SeqNo,OutP.pRowID As VPOOutputpRowID,OutP.VPOMRPRefID,OutP.MRPOutputMaterialID,OutP.MaterialID,OutP.Qty,Isnull(OutP.AddOnInfo,'') As AddOnInfo ,"
                strQry &= "OutP.recDirty,OutP.recEnable, OutP.recUser, OutP.recDt, OutP.recAddUser, OutP.recAddDt,Isnull(Color.MainDescr,'') As ColorDS,Isnull(OutP.ColorID,'') As ColorID,Isnull(OutP.SizeID,'') As SizeID,Isnull(Size.MainDescr,'') As SizeDS, "
                strQry &= "Left(Item.ItemNo,2) + Convert(varchar,Convert(int,Substring(Item.ItemNo,3,8))) As ItemDescr,Isnull(LTRIM(RTRIM(Item.ItemDescr)),'') As ItemFullDescr,Isnull(Item.UnitID,'') As CUnitID,Isnull(CUnit.MainDescr,'') As CUnitName,IsNull(OutP.DelvFrom,'') As DelvPlaceID,Isnull(Place.MainDescr,'') As DelvPlace,'' As ItemTypeID,'' As CategoryID,Isnull(OutP.IsGSMApplicable,0) AS IsGSMApplicable ,Isnull(OutP.GSM,0) AS GSM, "

                strQry &= " IsNull(( Select Sum(IsNull(VPO_OUT.Qty,0)) from VPOOutputMaterialDtl VPO_OUT " & _
                    " Inner Join VPOMRPRef Ref on Ref.pRowID=VPO_OUT.VPOMRPRefID " & _
                    " Inner Join VPOHdr on VPOHdr.pRowID=Ref.VPOHdrID " & _
                    " Where VPO_OUT.MRPOutputMaterialID=OutP.MRPOutputMaterialID And VPOHdr.Status<>'50'  And VPO_OUT.pRowID<>OutP.pRowID " & _
                   " ),0) As REMQTY, "
                strQry &= " ISNull(MRPOUT.Quantity,0) As TQTY, "
                strQry &= " ISNULL(GenP.NumVal2,0) As IsColor,ISNULL(GenP.NumVal3,0) As IsSize "

                strQry &= "From VPOOutputMaterialDtl OutP "
                strQry &= "Inner join POMRPOutputMaterial MRPOUT on MRPOUT.pRowID=OutP.MRPOutputMaterialID "
                strQry &= "Left Join ItemMst Item on Item.pRowID=OutP.MaterialID  "
                strQry &= "Left Join GenMst Color On Color.pGenRowID=OutP.ColorID And Color.GenID='010'  "
                strQry &= "Left Join GenMst Size On Size.pGenRowID=Item.SizeGroupID And Size.GenID='025'  "
                strQry &= "Left Join GenMst CUnit On CUnit.pGenRowID=Isnull(Item.UnitID,'') And CUnit.GenID='050' "
                strQry &= "Left Join GenMst Place On Place.pGenRowID = OutP.DelvFrom And Place.GenID='445' "
                strQry &= "Left outer join GenMst GenP On Genp.pGenRowID = Item.ProdID And GenP.GenID ='035' "
                strQry &= "Where  OutP.VPOMRPRefID in (Select pRowID from VPOMRPRef Where Isnull(VPOHdrID,'')<>'' And Isnull(VPOHdrID,'')='" & pRowID & "' ) "
                'MRP Output Material Detail


                strQry &= "          " & Chr(253) & "            "
                strQry &= "Select CPDTL.VPOInputItemDtlID,SUM(Isnull(CPDTL.AcceptedQty,0)) As RQty "
                strQry &= "from ChallanPODtl CPDTL "
                strQry &= "Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID "
                strQry &= "Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID "
                strQry &= "Where CPDTL.recEnable=1 And CHDR.TrxType='" & IIf(strVPOTypeID = "31", "14", "31") & "' And CHDR.NumVal1=1 And CHDR.Status='70' "
                strQry &= "And IsNull(CPDTL.VPOInputItemDtlID,'') In (Select VOut.pRowID from VPOOutputMaterialDtl VOut Inner Join VPOMRPRef Ref on Ref.pRowID=VOut.VPOMRPRefID Where Ref.VPOHdrID='" & strpRowIDHdr & "' And Ref.recEnable=1 And VOut.recEnable=1) "
                strQry &= "Group By CPDTL.VPOInputItemDtlID "
            End If


            DataSet = CommonFxn.GetData(strQry)

            If IsNothing(DataSet) Then Return False

            dtHdr = DataSet.Tables(0)

            dtModLog = POFxn.CreateModLog



            '----- Audit Log --------------------------------------------------
            strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
            strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recAddUserName"))
            If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
            End If
            '------------------------------------------------------------------



            If dtHdr.Rows.Count < 1 Then Return False
            strVPOTypeID = dtHdr.Rows(0).Item("VPOTypeID")
            If dtHdr.Rows(0).Item("VendorID").ToString() = "" Then blnShowVendor = False Else blnShowVendor = True

            'MRP Ref----------------------------------------------------------->>Deepak
            strMRPCostSheetID = "" : strPActivityID = "" : strPActivityName = "" : strItemID = "" : strItemDescr = "" : strColorID = "" : strColorName = ""
            strSizeGroupID = "" : strSizeGroup = "" : strItemAddOn = "" : IsApprovalStatus = 0
            If DataSet.Tables.Count > 1 Then dtMRPRef_JWO = DataSet.Tables(1)
            strMRPCostSheetID = Trim(dtHdr.Rows(0).Item("MRPRefCostSheetID"))
            IsApprovalStatus = Trim(dtHdr.Rows(0).Item("ApprovalStatus"))
            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                dtMRPRef_I_JWO = DataSet.Tables(2) 'Input Material By Deepak
                dtMRPRef_O_JWO = DataSet.Tables(3) 'Output Material By Deepak
                dt_ChallanDtl = DataSet.Tables(4) 'Challan Material By Deepak
                strPActivityID = Trim(dtHdr.Rows(0).Item("PActivity")) 'Production ActivityID
                strPActivityName = Trim(dtHdr.Rows(0).Item("Activity"))

                strItemID = Trim(dtHdr.Rows(0).Item("ItemID")) 'Item ActivityID
                strItemDescr = Trim(dtHdr.Rows(0).Item("IntroCode"))

                strColorID = Trim(dtHdr.Rows(0).Item("ItemColorID"))
                strColorName = Trim(dtHdr.Rows(0).Item("ColorName"))

                strSizeGroupID = Trim(dtHdr.Rows(0).Item("ItemSizeGroupID"))
                strSizeGroup = Trim(dtHdr.Rows(0).Item("SizeGroup"))

                strItemAddOn = Trim(dtHdr.Rows(0).Item("ItemAddOnInfo"))
            End If
            'MRP Ref----------------------------------------------------------->>Deepak

            '----- Set Combo --------------------------------------------------
            If Not IsPostBack Then

                If strVPOTypeID = "01" Then
                    If blnShowVendor Then FrontObject.FillAssociateContact(cboMerch, "16", dtHdr.Rows(0).Item("VendorID"), "[Not Selected]", dtHdr.Rows(0).Item("VendorContact"))
                ElseIf strVPOTypeID = "11" Then
                    If blnShowVendor Then FrontObject.FillAssociateContact(cboMerch, "17", dtHdr.Rows(0).Item("VendorID"), "[Not Selected]", dtHdr.Rows(0).Item("VendorContact"))
                ElseIf strVPOTypeID = "31" Then
                    If blnShowVendor Then FrontObject.FillAssociateContact(cboMerch, "18", dtHdr.Rows(0).Item("VendorID"), "[Not Selected]", dtHdr.Rows(0).Item("VendorContact"))
                ElseIf strVPOTypeID = "36" Then
                    'If blnShowVendor Then FrontObject.FillAssociateContact(cboMerch, "16", dtVPo.Rows(0).Item("VendorID"), "[Not Selected]", dtVPo.Rows(0).Item("VendorContact"))
                End If

                FrontObject.FindDropDown(cboPaymentTerm, dtHdr.Rows(0).Item("PaymentTermID"))
                FrontObject.FindDropDown(cboCompany, dtHdr.Rows(0).Item("CompanyID"))
                If Not dtHdr.Rows(0).Item("CurrencyID").ToString() = "" Then
                    FrontObject.FindDropDown(cboCurrency, dtHdr.Rows(0).Item("CurrencyID"))
                End If

            End If
            sCompanyID = dtHdr.Rows(0).Item("CompanyID")
            LoadDetailPart()
            LoadTaxCalDataAndTermsConditions(pRowID)
            LoadPaymentMode()
            cboCurrency.Visible = iReadonly = 0 And cboCurrency.Items.Count > 1
            CheckMode()



            Return True
        End Function

        Protected Sub LoadDetailPart()
            Dim strSql As String
            Dim DS As DataSet
            strSql = "Select Row_Number() Over (Order By Dtl.pRowID) As SNo,Dtl.pRowID,Dtl.VPOHdrID,Dtl.ItemID,Isnull(Dtl.PurUnit,'') As PurUnit,Dtl.QtySet,Dtl.ItemPrice,Dtl.OrderQty,Dtl.Status,Dtl.recEnable,Dtl.recDirty,Isnull(Dtl.AddOn,'') As AddOn,Dtl.TAmount, " _
                      & " Isnull(GMst.MainDescr,'') As CUnit, "
            strSql &= "Isnull(Dtl.Unit,'') As Mat_CUnitID,Isnull((Select dbo.VPOMRPStr(Dtl.pRowID)),'') As MRPRef,  "
            strSql &= "IsNull((Select Count(*) from VPOMRPRef Where Isnull(VPOItemdtlID,'')=Dtl.pRowID),0) As ISMRPRef,IsNull((Select Sum(Isnull(MaterialQTY,0)) from VPOMRPRef Where Isnull(VPOItemdtlID,'')=Dtl.pRowID ),0) As ISMRPQTY,IsNull((Select Max(Isnull(Rate,0)) from VPOMRPRef Where Isnull(VPOItemdtlID,'')=Dtl.pRowID),0 ) As ISMRPRate, "
            strSql &= "Isnull(Mst.CategoryID,'') As Mat_CatID,Isnull(Mst.CategoryDs,'') As Mat_CatDs,dbo.RemoveZero(Isnull(Mst.ItemNo,''),2) As Mat_No,Isnull(Mst.ItemDescr,'') As Mat_Name,Mst.numVal1 As IsColor,Mst.numVal2 As IsSize,Isnull(Dtl.ColorID,'') As Mat_ColorID,Isnull(Color.MainDescr,'') As Mat_ColorDs,Isnull(Dtl.SizeID,'') As Mat_Width,"
            strSql &= "Isnull(Dtl.DelvPlace,'') As Mat_DPlaceID,Dtl.DelvDate As Mat_DelvDate,Isnull(Store.MainDescr,'') As Mat_DPlace,Isnull(Store.numval3,0) As Mat_DPlaceType,"
            strSql &= "Isnull(Dtl.AddOn,'') As Mat_AddOn,Dtl.OrderQty As Mat_OrderQty,Isnull(Dtl.TAmount,0) As TotalAmount,Isnull(Mst.ItemTypeID,'') As Mat_TypeID, "
            strSql &= "Isnull(0,0) As RQty,'' As StockDelvDate,Isnull(Dtl.IsGSMApplicable,0) As IsGSMApplicable,Isnull(Dtl.GSM,'') As GSM,Isnull((Select dbo.GetMaterialRate(Dtl.ItemID,VPOHdr.VPODate)),0) As MatRate "
            strSql &= " from VPOItemDtl Dtl " _
                    & " Inner Join VPOHdr on VPOHdr.pRowID=Dtl.VPOHdrID " _
                    & " Left Join VwMaterialMst Mst on Mst.pRowID=Dtl.ItemID" _
                    & " Left Join GenMst GMst On GMst.pGenRowID=Dtl.Unit And GMst.GenID='050' " _
                    & " Left Join GenMst PGMst On PGMst.pGenRowID=Dtl.PurUnit And PGMst.GenID='050' " _
                    & " Left Join GenMst Store On Store.pGenRowID=Isnull(Dtl.DelvPlace,'') And Store.GenID='445' "

            'Color
            strSql &= " Left Join GenMst Color On Color.pGenRowID=Dtl.ColorID And Color.GenID='010'  "
            'Color

            'Size
            strSql &= " Left Join GenMst Size On Size.pGenRowID=Dtl.SizeID And Size.GenID='025'  "
            'Size

            strSql &= "Where Dtl.recEnable=1 And Dtl.VPOHdrID='" & strpRowIDHdr & "'  "


            'Input And Output Material And Material Process Load Data By Deepak 17 Oct,2014
            If strVPOTypeID = "11" Then
                strSql &= "          " & Chr(253) & "            "
                strSql &= " Select *, t.IssuedQty1 - t.ReturnedQty As IssuedQty From (Select RM.prowID,Isnull(RM.SNo,0) As SNo,VPOMat.pRowID As VPOItemDtlID, RM.RMaterialID,Isnull(RM.CUnitID,'') As CUnitID,Isnull(RM.PUnitID,'') As PUnitID,Isnull(RM.ColorID,'') as ColorID,Isnull(Color.MainDescr,'') as ColorDS,Isnull(RM.Width,'') As Width,Isnull(RM.QtyCalType,0) As QtyCalType,Isnull(RM.QtyCalValue,0) As QtyCalValue,Isnull(RM.TQty,0) As TQty,Isnull(RM.IssueQty,0) As IssueQty,RM.recEnable,"
                strSql &= " dbo.RemoveZero(Isnull(RMat.ItemNo,''),2) As RMat_No,Isnull(RMat.ItemDescr,'') As RMat_Name,Isnull(RMat.CategoryID,'') As RMat_CatID,Isnull(RMat.CategoryDS,'') As RMat_CatDS,Isnull(RMat.Numval1,0) As IsColor,Isnull(RMat.Numval2,0) As IsSize,Isnull(RM.IssuePlaceID,'') as IssuePlaceID,Isnull(Store.MainDescr,'') As IssuePlace,RM.IssueDate,0 As InsertUpdateFlag, "
                strSql &= " (Select [dbo].[StockInHand](0,'" & sCompanyID & "','" & sFinID & "',Isnull(RM.IssuePlaceID,''),RM.RMaterialID,Isnull(RM.ColorID,''),Isnull(RM.Width,''),GetDate())) As StockQty,"
                strSql &= " Isnull((Select Sum(Isnull(CPDTL.Qty,0)) As IsRef from ChallanPODTL CPDTL  " & _
                                " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') " & _
                                " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'')  " & _
                                " Inner Join VPORawMaterial TRW on TRW.pRowID=Isnull(CPDTL.VPOInputItemDTLID,'') " & _
                                " Where  CHdr.TrxType='23'  And CHdr.Status='70' And TRW.pRowID=RM.pRowID),0) As IssuedQty1, "
                strSql &= " ISNULL((Select Sum(Isnull(CPDTL.Qty,0)) " & _
                                " From ChallanPODTL CPDTL " & _
                                " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') " & _
                                " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') " & _
                                " Where CHdr.TrxType='53'  And CHdr.Status='70' And CPDTL.VPOItemDtlID=VPOMat.pRowID " & _
                                " And CHdr.ChallanRefID in (Select hdr.pRowID From ChallanHdr hdr Inner Join ChallanDtl dtl On dtl.ChallanHDrID = hdr.pROwID Inner Join ChallanPODtl podtl On podtl.ChallanDtlID = dtl.pRowID And podtl.VPOInputItemDTLID = RM.pRowID Where hdr.TrxType = '23' And hdr.Status = '70')),0) As ReturnedQty "
                strSql &= " From VPORawMaterial RM"
                strSql &= " Left Join VPOItemDtl VPOMat on VPOMat.pRowID=RM.VPOItemDtlID"
                strSql &= " Left Join vwMaterialMst RMat on RMat.pRowID=RM.RMaterialID"
                strSql &= " Left Join GenMst Store On Store.pGenRowID=Isnull(RM.IssuePlaceID,'') And Store.GenID='445'"
                strSql &= " Left Join GenMst Color On Color.pGenRowID=Isnull(RM.ColorID,'') And Color.GenID='010' "
                strSql &= " Where RM.recEnable=1 And VPOMat.recEnable=1  And VPOMat.VPOHdrID In ('" & strpRowIDHdr & "')) t "

                strSql &= "          " & Chr(253) & "            "
                strSql &= " Select MProc.pRowID,Isnull(MProc.VPOItemDtlID,'') As VPOItemDtlID,VPORawMatID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage,Isnull(TotalValue,0) As TotalValue, MProc.recEnable As IsSelected, 1 As recDirty,Isnull(MRPRefRate,0) As MRPRefRate,Isnull(MRPRefWastePage,0) As MRPRefWastePage,0 As InsertUpdateFlag, " & _
                         " Isnull((Select Isnull(MstPR.Rate,0) from MaterialMstProcessDetail MstPR Where MstPR.MaterialID=VDTL.ItemID And MstPR.ProcessID=MProc.ProcessID And MstPR.recEnable=1 ),0) As PRMasterRate " & _
                         " From VPOItemProcess MProc " & _
                         " Inner Join VPOItemDtl VDTL on VDTL.pRowID=MProc.VPOItemDtlID " & _
                         " Left Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And gmProc.GenID = '045' And gmProc.numVal3 = 8 " & _
                         " Where MProc.VPOItemDtlID In (Select pRowID from VPOItemDtl Where VPOHdrID='" & strpRowIDHdr & "' And recEnable=1)  Order By MProc.VPOItemDtlID,MProc.SeqNo"

                strSql &= "          " & Chr(253) & "            "
                strSql &= " Select Ref.SeqNo,MRP.POItemDtlID,MRP.pRowID As MRPNo,CS.pRowID As CS_RowID,Ref.pRowID As MRPRef_RowID,Isnull(Ref.VPOItemDtlID,'') As VPOItemDtlID,"
                strSql &= " Isnull(Ref.MaterialQty,0) As Ref_Qty,Isnull(Ref.AddOnInfo,'') As AddOnInfo,Ref.RecEnable As IsSelected,0 As InsertUpdateFlag, ISNULL(Ref.ActualRefQty,0) As ActualRefQty "
                strSql &= " from VPOMRPRef Ref "
                strSql &= " Left Join POMRPCostSheet CS on CS.pRowID=Isnull(Ref.MRPCostSheetID,'') "
                strSql &= " Left Join POMRPHdr MRP on MRP.pRowID=CS.POMRPHdrID "
                strSql &= " Where Ref.recEnable=1 And Isnull(VPOItemDtlID,'') in (Select pRowID from VPOItemDtl Where VPOHdrID='" & strpRowIDHdr & "' And recEnable=1 ) "

                strSql &= "          " & Chr(253) & "            "
                strSql &= "Select CPDTL.VPOItemDtlID,SUM(Isnull(CPDTL.AcceptedQty,0)) As RQty "
                strSql &= "from ChallanPODtl CPDTL "
                strSql &= "Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID "
                strSql &= "Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID "
                strSql &= "Where CPDTL.recEnable=1 And CHDR.TrxType='13' And CHDR.NumVal1=0 And CHDR.Status='70' "
                strSql &= "And CPDTL.VPOItemDtlID In (Select pRowID from VPOItemDtl Where VPOHDRID='" & strpRowIDHdr & "' And recEnable=1) "
                strSql &= "Group By CPDTL.VPOItemDtlID "

            ElseIf strVPOTypeID = "01" Then
                strSql &= "          " & Chr(253) & "            "
                strSql &= "Select CPDTL.VPOItemDtlID,SUM(Isnull(CPDTL.AcceptedQty,0)) As RQty "
                strSql &= "from ChallanPODtl CPDTL "
                strSql &= "Inner Join ChallanDTL CDTL on CDTL.pRowID=CPDTL.ChallanDTLID "
                strSql &= "Inner Join ChallanHdr CHDR on CHDR.pRowID=CDTL.ChallanHdrID "
                strSql &= "Where CPDTL.recEnable=1 And CHDR.TrxType='11' And CHDR.NumVal1=0 And CHDR.Status='70' "
                strSql &= "And CPDTL.VPOItemDtlID In (Select pRowID from VPOItemDtl Where VPOHDRID='" & strpRowIDHdr & "' And recEnable=1) "
                strSql &= "Group By CPDTL.VPOItemDtlID "
            End If
            'Input And Output Material And Material Process Load Data By Deepak 17 Oct,2014




            DS = CommonFxn.GetData(strSql)
            dtVPODtl = DS.Tables(0)
            ' If dtVPODtl.Rows.Count < 1 Then Exit Sub


            'Output Material And Input Material And Process Table By Deepak 17 Oct,2014
            If strVPOTypeID = "11" Then
                If DS.Tables.Count > 1 Then
                    dt_RawMaterial = DS.Tables(1)
                    dt_RMat_Process = DS.Tables(2)
                    dt_Mat_MRPRef = DS.Tables(3)
                    dt_ChallanDtl = DS.Tables(4)
                End If
            ElseIf strVPOTypeID = "01" Then
                dt_ChallanDtl = DS.Tables(1)
            End If
            'Output Material And Input Material And Process Table By Deepak 17 Oct,2014

        End Sub

        Private Function LoadTaxCalDataAndTermsConditions(ByVal pRowID As String) As Boolean
            Dim strSql As String
            Dim DS As DataSet
            strSql = "Select VTax.pRowID As Row_ID,Isnull(VTax.VPOHdr_ID,'') As VPOHdr_ID,VTax.TaxHeadID,Isnull(MainDescr,'') As TaxHeadName, "
            strSql &= " Isnull(VTax.SeqNo,0) As SeqNo,Isnull(VTax.TaxFormulaType,0) As TaxFormulaType, "
            strSql &= " Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue,Isnull(TaxCalculateValue,0) As TaxCalculateValue,VTax.recEnable,VTax.recDirty from VPOTaxCalculation VTax "
            strSql &= " Left Join GenMst Gen on Gen.pGenRowID=VTax.TaxHeadID   "
            strSql &= " Where "
            strSql &= " Gen.GenID='115' And VTax.recEnable=1 "
            strSql &= " And Isnull(VTax.VPOHdr_ID,'')='" & pRowID & "' "

            strSql &= "          " & Chr(253) & "            "

            strSql &= "Select VT.pRowID As Row_ID,Isnull(VT.SeqNo,0) As SeqNo,VT.VPOHdr_ID,VT.TermACond_ID,VT.recEnable,VT.recDirty,"
            strSql &= "Isnull(Gen.MainDescr,'') As SName,Isnull(Gen.chrVal1,'') As Descripation,Numval1 As IsDefault "
            strSql &= "from VPOTermsAndConditions VT "
            strSql &= "Inner Join GenMst Gen on Gen.pGenRowID=VT.TermACond_ID "
            strSql &= "Where Gen.GenID='155' And VT.recEnable=1 "
            strSql &= "And Isnull(VT.VPOHdr_ID,'')='" & pRowID & "' Order By Isnull(VT.SeqNo,0) "

            DS = CommonFxn.GetData(strSql)
            If IsNothing(DS) Then Return False
            dt_TaxCalculation = DS.Tables(0)
            dt_TermsAndConditions = DS.Tables(1)
            Return True
        End Function

        ' -- Check Permission And Create Blank Table For New PO Generate-By Deepak 17 Oct,14
        Private Sub CheckMode()
            Dim blnHold, BlnEdit, blnApprove, blnClose, blnDelete, sChkRef, IsValid As Boolean

            iReadonlyMode = 0 : sChkRef = False : IsValid = False

            Dim i_Status As Integer
            IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & strVPOCaptionMainID & "~08")) > 0
            ' --------------------------------------------------------------------------------
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") 'Approve
            'blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018") 'Hold
            'blnHold = blnApprove : If Not blnHold Then blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
            BlnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") 'Close
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") 'Delete
            blnAddMaterial = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "051") 'Add Material
            blnAddMRPRef = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041") 'Add MRPRef
            blnPrint = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "055") 'Print
            ' --------------------------------------------------------------------------------
            If intMode = 2 Then
                i_Status = Val(dtHdr.Rows(0).Item("Status"))

                If i_Status <> 0 Then
                    blnAddMaterial = False
                    blnAddMRPRef = False
                End If

                If IsApprovalStatus > 0 Then
                    sChkRef = CheckAddRef()
                    If IsApprovalStatus = 1 And IsVPOApprovalEnabled And sChkRef Then
                        IsValid = False : sChkRef = False
                    Else
                        IsValid = True
                    End If

                End If

                'Cancel Button
                btnCancel.Visible = BlnEdit And (Val(i_Status) <> 65 And Val(i_Status) = 50)

                'Close

                btnClose.Visible = IsValid And blnClose




                'Approve Button
                btnApprove.Visible = IsVPOApprovalEnabled And blnApprove And Val(i_Status) = 20



                'Delete Button
                btnDelete.Visible = blnDelete And Val(i_Status) = 0


                'Update Button
                btnSubmit.Visible = (i_Status = 0 And BlnEdit)
                If (i_Status = 0 And BlnEdit) Then iReadonlyMode = 1

                btnReady.Visible = Val(i_Status) = 0 And BlnEdit

                btnRework.Visible = (i_Status = 20 Or i_Status = 70) And BlnEdit

                If i_Status = 70 Or (IsVPOApprovalEnabled = False And i_Status = 20) Then btnRework.Visible = sChkRef

                btnCopy.Visible = False

                btnHold.Visible = False

                'Hold Button
                'btnHold.Visible = blnHold And IIf(IsVPOApprovalEnabled, Val(i_Status) >= 70, Val(i_Status) = 20)
                'Rework Button
                'btnRework.Visible = (blnHold And i_Status = 20) Or (blnApprove And Val(i_Status) > 20)



            End If

            ' Line added by Mohit to support Send Mail if Price higher than MRP Rate -- ON 21 Mar 2015
            If Val(i_Status) = 20 AndAlso IsSendMail() Then blnShowSendMailDialog = True

        End Sub
        ' -- Check Permission And Create Blank Table For New PO Generate-By Deepak 17 Oct,14

        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem
            mnuPOOptions.Items.Clear()

            'New VPO Generate Mode By Deepak 10 Oct,14
            If intMode = 1 Then
                ' --- Add VPO ------------------------------------
                If btnAddVPO.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(strVPOName <> "", strVPOName, "Generate PO"), "javascript:ClickServerSizeButton(" & Chr(34) & btnAddVPO.ClientID & Chr(34) & ")", "..\..\sysImages\add.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------
            End If

            'Edit VPO Mode
            If intMode = 2 Then



                ' --- Ready VPO ------------------------------------
                If btnSubmit.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Update", "javascript:ClickServerSizeButton(" & Chr(34) & btnSubmit.ClientID & Chr(34) & ")", "..\..\sysImages\icon_Save.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------


                ' --- Ready VPO ------------------------------------
                If btnReady.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Ready", "javascript:ClickServerSizeButton(" & Chr(34) & btnReady.ClientID & Chr(34) & ")", "..\..\sysImages\ready_star.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If


                ' --- Save VPO As ---------------------------------
                If btnCopy.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Save As", "javascript:ClickServerSizeButton(" & Chr(34) & btnCopy.ClientID & Chr(34) & ")", "..\..\sysImages\icon_SaveAll.gif")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Hold VPO ------------------------------------
                If btnHold.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, "Hold", "javascript:ClickServerSizeButton(" & Chr(34) & btnHold.ClientID & Chr(34) & ")", FrontObject.VPOStatus(20))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Cancel PO -----------------------------------
                If btnCancel.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Cancel", "javascript:CancelPO(" & Chr(34) & btnCancelSet.ClientID & Chr(34) & ")", FrontObject.VPOStatus(50))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Close PO -----------------------------------
                If btnClose.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Close", "javascript:ClickServerSizeButton(" & Chr(34) & btnClose.ClientID & Chr(34) & ")", FrontObject.VPOStatus(65))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Delete PO -----------------------------------
                If btnDelete.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Delete", "javascript:ClickServerSizeButton(" & Chr(34) & btnDelete.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.CrossRed))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------

                ' --- Rework PO -----------------------------------
                If btnRework.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Rework", "javascript:ClickServerSizeButton(" & Chr(34) & btnRework.ClientID & Chr(34) & ")", FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.UndoIcon))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------



                ' --- Approve PO ----------------------------------
                If btnApprove.Visible Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Approve", "javascript:ClickServerSizeButton(" & Chr(34) & btnApprove.ClientID & Chr(34) & ")", FrontObject.PurchaseOrderStatus(70, , True))
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' ------------------------------------------------


                ' === Print Sub Menu ================================================================
                If blnPrint Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, " Print", "javascript:PrintDocs('" & Trim(strVPOTypeID) & "','" & Trim(strpRowIDHdr) & "','VPO',1)", "..\..\sysImages\Print.jpg")
                    mnuPOOptions.Items.Add(c1MenuItem)
                    mnuPOOptions.Items(mnuPOOptions.Items.Count - 1).DisplayVisible = Trim(strpRowIDHdr) <> "" And Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~14")) < 1
                End If

                ' --- Tab View / Classic View ---------------------------
                If (CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~56") = 1) Then
                    c1MenuItem = FrontObject.CreateC1MenuItem(0, IIf(IsTabView = 0, "Tab View", "Classic View"), "javascript:SetTabViewConfig(" & Chr(34) & "VPOENTRY" & Chr(34) & ",this,true);")
                    mnuPOOptions.Items.Add(c1MenuItem)
                End If
                ' --------------------------------------------------

                ' --- Build Menu ---------------------------------

                'strQry = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCaptionMainID & "~01")
                'FrontObject.CreateChildC1MenuItem(c1MenuItem, Val(strQry) + 102, strQry & " Print", "javascript:PrintDocs('" & Trim(strVPOTypeID) & "','" & Trim(strpRowIDHdr) & "','VPO',1)")


            End If

            mnuPOOptions.ClickToOpen = CBool(CommonFxn.User.ScreenType)
        End Sub

        Private Sub LoadPaymentMode()
            strQry = "Select Isnull(MainDescr,'') As Descr,pGenRowID As ID,Numval1,Numval2,Numval3 from GenMSt Where GenID='110' Order By Isnull(MainDescr,'') "
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) Then Exit Sub
            dt_PaymentMode = DataSet.Tables(0)
        End Sub

        Protected Function CheckAddRef() As Boolean
            Dim IsRef As Integer = 0
            Dim strSql As String = ""
            Dim DS As DataSet
            If strVPOTypeID = "01" Then
                strSql = "Select Isnull(Count(*),0) As IsRef from ChallanPODTL CPDTL "
                strSql &= " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strSql &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strSql &= "Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') "
                strSql &= " Where VDTL.VPOHdrID='" & strpRowIDHdr & "' And CHdr.TrxType='11'  "
            ElseIf strVPOTypeID = "11" Then
                strSql = "Select Sum(Isnull(IsRef,0)) As IsRef From ( "
                strSql &= " Select Isnull(Count(*),0) As IsRef from ChallanPODTL CPDTL  "
                strSql &= " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strSql &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strSql &= " Inner Join VPOItemDTL VDTL on VDTL.pRowID=Isnull(CPDTL.VPOItemDTLID,'') "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=VDTL.VPOHdrID  Where VDTL.VPOHdrID='" & strpRowIDHdr & "' And CHdr.TrxType='13' "
                strSql &= " Union All "
                strSql &= " Select Isnull(Count(*),0) As IsRef from ChallanPODTL CPDTL  "
                strSql &= " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strSql &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strSql &= " Inner Join VPORawMaterial RM on RM.pRowID=Isnull(CPDTL.VPOInputItemDtlID,'') "
                strSql &= " Inner Join VPOItemDTL VDTL on VDTL.pRowID=RM.VPOItemDTLID "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=VDTL.VPOHdrID  Where VDTL.VPOHdrID='" & strpRowIDHdr & "' And CHdr.TrxType='23' "
                strSql &= " ) As T "
            ElseIf strVPOTypeID = "31" Then
                strSql = "Select Sum(Isnull(IsRef,0)) As IsRef From ( "
                strSql &= " Select Isnull(Count(*),0) As IsRef from ChallanPODTL CPDTL   "
                strSql &= " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strSql &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strSql &= " Inner Join VPOOutputMaterialDTL V_Out on V_Out.pRowID=Isnull(CPDTL.VPOInputItemDtlID,'') "
                strSql &= " Inner Join VPOMRPRef VMRPRef on VMRPRef.pRowID=V_Out.VPOMRPRefID "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=VMRPRef.VPOHdrID Where VMRPRef.VPOHdrID='" & strpRowIDHdr & "'  And CHdr.TrxType='14' "
                strSql &= " Union All "
                strSql &= " Select Isnull(Count(*),0) As IsRef from ChallanPODTL CPDTL  "
                strSql &= " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strSql &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strSql &= " Inner Join VPOInputMaterialDTL V_Inp on V_Inp.pRowID=Isnull(CPDTL.VPOInputItemDtlID,'') "
                strSql &= " Inner Join VPOMRPRef VMRPRef on VMRPRef.pRowID=V_Inp.VPOMRPRefID "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=VMRPRef.VPOHdrID  Where VMRPRef.VPOHdrID='" & strpRowIDHdr & "'  And CHdr.TrxType='24' "
                strSql &= " ) As T "
            Else
                strSql = "Select Sum(Isnull(IsRef,0)) As IsRef From ( "
                strSql &= " Select Isnull(Count(*),0) As IsRef from ChallanPODTL CPDTL   "
                strSql &= " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strSql &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strSql &= " Inner Join VPOOutputMaterialDTL V_Out on V_Out.pRowID=Isnull(CPDTL.VPOInputItemDtlID,'') "
                strSql &= " Inner Join VPOMRPRef VMRPRef on VMRPRef.pRowID=V_Out.VPOMRPRefID "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=VMRPRef.VPOHdrID Where VMRPRef.VPOHdrID='" & strpRowIDHdr & "'  "
                strSql &= " Union All "
                strSql &= " Select Isnull(Count(*),0) As IsRef from ChallanPODTL CPDTL  "
                strSql &= " Inner Join ChallanDTL CDTL on CDTL.pRowID=Isnull(CPDTL.ChallanDTLID,'') "
                strSql &= " Inner Join ChallanHdr CHdr on CHdr.pRowID=Isnull(CDTL.ChallanHdrID,'') "
                strSql &= " Inner Join VPOInputMaterialDTL V_Inp on V_Inp.pRowID=Isnull(CPDTL.VPOInputItemDtlID,'') "
                strSql &= " Inner Join VPOMRPRef VMRPRef on VMRPRef.pRowID=V_Inp.VPOMRPRefID "
                strSql &= " Inner Join VPOHdr Hdr on Hdr.pRowID=VMRPRef.VPOHdrID  Where VMRPRef.VPOHdrID='" & strpRowIDHdr & "' "
                strSql &= " ) As T "
            End If
            DS = CommonFxn.GetData(strSql)
            If IsNothing(DS) Then Return False
            If DS.Tables(0).Rows.Count < 1 Then Return False
            IsRef = Val(DS.Tables(0).Rows(0).Item("IsRef"))
            If IsRef > 0 Then Return False
            Return True
        End Function

#End Region

#Region "Common Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            ' ------------------------------Save Material Details  ------------------------------

            Dim blnHdrDirty As Boolean
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            blnHdrDirty = GetVPOHeader()
            blnHdrDirty = True
            If blnHdrDirty Then

                If Not SaveVPO("") Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

                POFxn.UpdateModLog(dtModLog)
            End If
            ' ------------------------------Save Material Details  ------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")
            LoadDataTables(strpRowIDHdr)
            blnRefresh = True

            'ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", " VPO_AfterHeader('" & strpRowIDHdr & "','" & strOptionID & "','" & strVPOCaptionMainID & "','" & strVPOTypeID & "');", True)
            'System.Web.HttpContext.Current.Response.Redirect(Request.RawUrl)
        End Sub

        'Update VPO Header Part By Deepak 06 Oct,14
        Private Function SaveVPO(ByVal strPOStatus As String) As Boolean
            Dim iError As Integer

            iError = 0

            '-- Check if VPO No. If Not Exist Then Create ---------------------------------------By Deepak 07 Oct,2014
            Dim Ds As DataSet : Dim VPONumber As String
            VPONumber = dtHdr.Rows(0).Item("IIVPoNo").ToString()
            If CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID) And VPONumber <> "" Then
                strQry = " Select pRowID, VPODate from VPOHdr " & _
                    "     Where VPOTypeID='" & strVPOTypeID & "' And  Isnull(IIVPoNo,'')<>'' And Isnull(IIVPoNo,'') = '" & Replace(Trim(dtHdr.Rows(0).Item("IIVPoNo")), "'", "''") & "' " & _
                    "       And pRowID <> '" & Trim(strpRowIDHdr) & "' "
                Ds = CommonFxn.GetData(strQry)
                If Ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("The " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCaptionMainID & "~" & strVPOCaptionMainID & "")) & " (" & Trim(dtHdr.Rows(0).Item("IIVPoNo")) & ") has already being entered " _
                        & "on " & CommonFxn.DateCheck.DateToString(Ds.Tables(0).Rows(0).Item("VPODate"), intDtFormat, True, True) & ". " _
                        & "Cannot save.")
                    Return False
                End If
            ElseIf Not CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID) And VPONumber = "" Then
                CommonFxn.CodeGenerationLogic.GenerateNumber(strVPOCaptionMainID, strpRowIDHdr)
            End If
            '-- Check if VPO No. If Not Exist Then Create ---------------------------------------By Deepak 07 Oct,2014


            'Update VPOHdr Table---------------------------------------By Deepak 07 Oct,2014
            strQry = " Update VPOHdr set " & _
                " VPODate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VPODate"))) & ", " & _
                " DelvDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate"))) & ", " & _
                " DelvPlace  = " & IIf(Trim(dtHdr.Rows(0).Item("DelvPlace")) = "", " '' ", "'" & dtHdr.Rows(0).Item("DelvPlace") & "'") & ", " & _
                " CompanyID  = " & IIf(Trim(dtHdr.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtHdr.Rows(0).Item("CompanyID") & "'") & ", " & _
                " PaymentTermID = " & IIf(Trim(dtHdr.Rows(0).Item("PaymentTermID")) = "", "Null", "'" & dtHdr.Rows(0).Item("PaymentTermID") & "'") & ", "
            If strVPOTypeID <> "36" Then
                strQry &= " VPO_TotalAmt = " & Val(dtHdr.Rows(0).Item("VPO_TotalAmt")) & ", "
                strQry &= " VPO_TotalTax = " & Val(dtHdr.Rows(0).Item("VPO_TotalTax")) & ", "
                strQry &= " IsAdvPayment = " & IIf(Trim(dtHdr.Rows(0).Item("IsAdvPayment")) = "", "Null", "'" & dtHdr.Rows(0).Item("IsAdvPayment") & "'") & ", "
                strQry &= " AdvPayment_ID = " & IIf(Trim(dtHdr.Rows(0).Item("AdvPayment_ID")) = "", "Null", "'" & dtHdr.Rows(0).Item("AdvPayment_ID") & "'") & ", "
                strQry &= " AdvPayment_Name = " & IIf(Trim(dtHdr.Rows(0).Item("AdvPayment_Name")) = "", "Null", "'" & dtHdr.Rows(0).Item("AdvPayment_Name") & "'") & ", "
                strQry &= " AdvPayment_No = " & IIf(Trim(dtHdr.Rows(0).Item("AdvPayment_No")) = "", "Null", "'" & dtHdr.Rows(0).Item("AdvPayment_No") & "'") & ", "
                strQry &= " AdvPayment_Date = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AdvPayment_Date"))) & ", "
                strQry &= " AdvPayment_Amt = " & Val(dtHdr.Rows(0).Item("AdvPayment_Amt")) & ", "
                strQry &= " AdvPayment_Remark = " & IIf(Trim(dtHdr.Rows(0).Item("AdvPayment_Remark")) = "", "Null", "'" & dtHdr.Rows(0).Item("AdvPayment_Remark") & "'") & ", "
            End If
            strQry &= " VendorContact  = " & IIf(Trim(dtHdr.Rows(0).Item("VendorContact")) = "", " '' ", "'" & dtHdr.Rows(0).Item("VendorContact") & "'") & ", "


            'If Production Activity Selected
            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                strQry &= " PActivity  = " & IIf(Trim(dtHdr.Rows(0).Item("PActivity")) = "", " '' ", "'" & dtHdr.Rows(0).Item("PActivity") & "'") & ", "
                strQry &= " ItemID  = " & IIf(Trim(dtHdr.Rows(0).Item("ItemID")) = "", " '' ", "'" & dtHdr.Rows(0).Item("ItemID") & "'") & ", "
                strQry &= " ItemColorID  = " & IIf(Trim(dtHdr.Rows(0).Item("ItemColorID")) = "", " '' ", "'" & dtHdr.Rows(0).Item("ItemColorID") & "'") & ", "
                strQry &= " ItemSizeGroupID  = " & IIf(Trim(dtHdr.Rows(0).Item("ItemSizeGroupID")) = "", " '' ", "'" & dtHdr.Rows(0).Item("ItemSizeGroupID") & "'") & ", "
                strQry &= " MRPRefCostSheetID  = " & IIf(Trim(dtHdr.Rows(0).Item("MRPRefCostSheetID")) = "", " '' ", "'" & dtHdr.Rows(0).Item("MRPRefCostSheetID") & "'") & ", "
                'strQry &= " ItemAddOnInfo  = " & IIf(Trim(dtHdr.Rows(0).Item("ItemAddOnInfo")) = "", " '' ", "'" & dtHdr.Rows(0).Item("ItemAddOnInfo") & "'") & ", "
            End If
            'If Production Activity Selected


            strQry &= " CurrencyID  = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "''", "'" & dtHdr.Rows(0).Item("CurrencyID") & "'") & ", " & _
           " VPORemark = '" & Replace(dtHdr.Rows(0).Item("VPORemark"), "'", "''") & "', "
            If CommonFxn.CodeGenerationLogic.IsFeedable(strVPOCaptionMainID) Then
                strQry &= " IIVPoNo = '" & Replace(Trim(dtHdr.Rows(0).Item("IIVPoNo")), "'", "''") & "', "
            End If


            strQry &= " recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                      " Where pRowID = '" & strpRowIDHdr & "' "

            iError = CommonFxn.ExecuteQuery(strQry, strpRowIDHdr, "Updation", "VPOHdr")
            If iError < 0 Then
                ErrorCode2Msg("Could not Update VPO Header!")
                strsql = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & strQry & "|"
                Return False
            End If

            'Update VPOHdr Table---------------------------------------By Deepak 07 Oct,2014


            'VPO_01 Insert And Update--------------------------------------------------------------By Deepak
            If strVPOTypeID = "01" Then
                If Get_Material_01() Then
                    If Trim(strpRowIDHdr) <> "" Then
                        If Not Save_Material_01(strpRowIDHdr, dtVPODtl) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            LoadDetailPart()
                            Return False
                        End If
                    End If
                End If
            End If
            'VPO_01 Insert And Update--------------------------------------------------------------By Deepak

            'VPO_11 Insert And Update--------------------------------------------------------------By Deepak
            If strVPOTypeID = "11" Then
                If Get_Material() Then
                    If Not Save_Material(strpRowIDHdr) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        LoadDetailPart()
                        Return False
                    End If
                End If
            End If
            'VPO_11 Insert And Update--------------------------------------------------------------By Deepak


            'MRP Ref Insert And Update--------------------------------------------------------------By Deepak
            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                If Get_VPOMRPRef_List() Then
                    If Trim(strpRowIDHdr) <> "" Then
                        If Not Save_MRPRef_31_36(strpRowIDHdr) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update MRP Ref Detail!")
                            Return False
                        End If
                    End If
                End If
            End If

            'MRP Ref Insert And Update--------------------------------------------------------------By Deepak

            'Tax Calculation Insert Update----------------------------------------------------------By Deepak
            If ("_01_11_31_").IndexOf(strVPOTypeID) > 0 Then
                If Get_TaxCalculation(strpRowIDHdr) Then
                    If Not Save_TaxCalculation(strpRowIDHdr) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                    End If
                End If

                If Get_TermsAndConditions(strpRowIDHdr) Then
                    If Not Save_TermsAndConditions(strpRowIDHdr) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                    End If
                End If
            End If
            'Tax Calculation Insert Update----------------------------------------------------------By Deepak




            Return True
        End Function

        'Tax Calculation Insert Update------------------------------------------------By Deepak  02-MAR 2015
        Private Function Save_TaxCalculation(ByVal sVPOHdr_ID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, str_RowID, str_TaxRowID As String
            If IsNothing(dt_TaxCalculation) Then Return False
            For i = 0 To dt_TaxCalculation.Rows.Count - 1
                str_RowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                IsSelected = Val(dt_TaxCalculation.Rows(i).Item("recEnable"))

                If str_RowID = "" Then
                    If IsSelected < 1 Then Continue For
                    str_TaxRowID = CommonFxn.GenerateNewID("VPOTaxCalculation")
                    strQry = "Insert into VPOTaxCalculation (pRowID, LocID, VPOHdr_ID,TaxHeadID, SeqNo,TaxFormulaType,TaxFormulaValue,TaxCalculateValue, " & _
                       " recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                       " Values( '" & str_TaxRowID & "', " & _
                       " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                       " '" & sVPOHdr_ID & "'," & _
                       " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "'," & _
                       " " & Val(dt_TaxCalculation.Rows(i).Item("SeqNo")) & ", " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & "', " & _
                       " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & "', " & _
                        " '" & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & "', " & _
                       " 1, 1, getDate()," & _
                       " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Tax Calculation Head!")
                        Return False
                    End If
                Else
                    str_TaxRowID = Trim(dt_TaxCalculation.Rows(i).Item("Row_ID"))
                    If IsSelected = 1 Then

                        If dt_TaxCalculation.Rows(i).Item("recDirty") < 1 Then Continue For

                        strQry = "Update VPOTaxCalculation Set " & _
                            " SeqNo = " & dt_TaxCalculation.Rows(i).Item("SeqNo") & ", " & _
                            " TaxFormulaType = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaType") & ", " & _
                            " TaxFormulaValue = " & dt_TaxCalculation.Rows(i).Item("TaxFormulaValue") & ", " & _
                            " TaxCalculateValue = " & dt_TaxCalculation.Rows(i).Item("TaxCalculateValue") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOHdr_ID,'') = '" & sVPOHdr_ID & "'" & _
                            " And pRowID ='" & Trim(str_TaxRowID) & "' "


                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Tax Calculation Head!")
                            Return False
                        End If

                    Else
                        strQry = "Delete From VPOTaxCalculation  Where Isnull(VPOHdr_ID,'') = '" & sVPOHdr_ID & "' And pRowID ='" & Trim(str_TaxRowID) & "'  "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete Tax Calculation Head!")
                            Return False
                        End If

                    End If


                End If

            Next
            Return True
        End Function

        'Terms & Conditions Insert Update---------------------------------------------By Deepak  04-APR 2015
        Private Function Save_TermsAndConditions(ByVal sVPOHdr_ID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, str_RowID, str_TAC_RowID As String
            If IsNothing(dt_TermsAndConditions) Then Return False
            For i = 0 To dt_TermsAndConditions.Rows.Count - 1
                str_RowID = Trim(dt_TermsAndConditions.Rows(i).Item("Row_ID"))
                IsSelected = Val(dt_TermsAndConditions.Rows(i).Item("recEnable"))
                If str_RowID = "" Then
                    If IsSelected < 1 Then Continue For
                    str_TAC_RowID = CommonFxn.GenerateNewID("VPOTermsAndConditions")
                    strQry = "Insert into VPOTermsAndConditions (pRowID, LocID, VPOHdr_ID,TermACond_ID,SeqNo, " & _
                       " recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                       " Values( '" & str_TAC_RowID & "', " & _
                       " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                       " '" & sVPOHdr_ID & "'," & _
                       " '" & Trim(dt_TermsAndConditions.Rows(i).Item("TermACond_ID")) & "'," & _
                       " " & Val(dt_TermsAndConditions.Rows(i).Item("SeqNo")) & ", " & _
                       " 1, 1, getDate()," & _
                       " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert terms and conditions!")
                        Return False
                    End If
                Else
                    str_TAC_RowID = Trim(dt_TermsAndConditions.Rows(i).Item("Row_ID"))
                    If IsSelected = 1 Then

                        If dt_TermsAndConditions.Rows(i).Item("recDirty") < 1 Then Continue For

                        strQry = "Update VPOTermsAndConditions Set " & _
                            " SeqNo = " & Val(dt_TermsAndConditions.Rows(i).Item("SeqNo")) & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOHdr_ID,'') = '" & sVPOHdr_ID & "'" & _
                            " And pRowID ='" & Trim(str_TAC_RowID) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update terms and conditions!")
                            Return False
                        End If

                    Else
                        strQry = "Delete From VPOTermsAndConditions  Where Isnull(VPOHdr_ID,'') = '" & sVPOHdr_ID & "' And pRowID='" & str_TAC_RowID & "'  "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete terms and conditions!")
                            Return False
                        End If

                    End If


                End If

            Next
            Return True
        End Function

#End Region

#Region "Common Get Data "
        Private Function GetVPOHeader() As Boolean
            Dim blnDirty As Boolean
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IIVPoNo", Trim(Request("txtIIPONo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VPODate", Request("txtReciptDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DelvDate", Request("txtDelvDate"), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CompanyID", cboCompany.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorContact", cboMerch.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "CurrencyID", cboCurrency.SelectedValue, blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "DelvPlace", Trim(Request("hdhdDelvPlaceID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VPORemark", Request("txtVPORemarks"), blnDirty)

            If strVPOTypeID <> "36" Then
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VPO_TotalAmt", Val(Request("txtVPOValue")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VPO_TotalTax", Val(Request("txtVPOTotalTax")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "IsAdvPayment", Val(Request("ChkAPayment")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_ID", Trim(Request("hdPaymentModeID")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_No", Trim(Request("txtAPaymentNo")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_Name", Trim(Request("txtAPaymentName")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_Date", Request("txtAPaymentDate"), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_Amt", Val(Request("txtAPayment")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "AdvPayment_Remark", Trim(Request("txtAPaymentRemark")), blnDirty)
            End If



            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                If Trim(Request("hdActivityID")) <> "" And Trim(Request("hdAddCostSheetID")) <> "" And Trim(Request("hdItemID_O")) <> "" Then
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PActivity", Trim(Request("hdActivityID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "MRPRefCostSheetID", Trim(Request("hdAddCostSheetID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemID", Trim(Request("hdItemID_O")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemColorID", Trim(Request("hdSColorID_O")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemSizeGroupID", Trim(Request("hdSizeGroupID_O")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemAddOnInfo", Trim(Request("txtItemAddOn_O")), blnDirty)
                End If
                If (Trim(Request("hdMRPRef_Save")) <> "" And intMode = 2) Then blnDirty = True
            End If
            If blnDirty Then Return True

            Return False
        End Function

        Private Function Get_TaxCalculation(ByVal strpRowIDHdr As String) As Boolean
            Dim A As Integer
            Dim sTaxStr, sMainArr(), sSubArr(), sRow_ID As String
            Dim dr(), Ndr As DataRow : Dim blnDirty As Boolean
            sTaxStr = ""
            sTaxStr = Trim(Request("hdSave_" & strTaxesCalculation & ""))
            If sTaxStr = "" Then Return False
            sMainArr = Split(sTaxStr, "|")
            For A = 0 To sMainArr.Length - 1
                If sMainArr(A) = "" Then Continue For
                sSubArr = sMainArr(A).Split("~")
                If sSubArr.Length < 6 Then Continue For
                sRow_ID = Trim(sSubArr(1))
                If sRow_ID <> "" And sRow_ID.Length = 10 Then
                    dr = dt_TaxCalculation.Select("Row_ID = '" & sRow_ID & "'")
                Else
                    dr = dt_TaxCalculation.Select("Row_ID = 'N_W'")
                End If


                If dr.Length < 1 Then
                    Ndr = dt_TaxCalculation.NewRow()
                    Ndr("Row_ID") = ""
                    Ndr("VPOHdr_ID") = strpRowIDHdr
                    Ndr("TaxHeadID") = Trim(sSubArr(2))
                    Ndr("SeqNo") = A + 1
                    Ndr("TaxFormulaType") = Val(sSubArr(3))
                    Ndr("TaxFormulaValue") = Val(sSubArr(4))
                    Ndr("TaxCalculateValue") = Val(sSubArr(5))
                    Ndr("recEnable") = Val(sSubArr(0))
                    Ndr("recDirty") = 1
                    dt_TaxCalculation.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = A + 1
                    dr(0).Item("TaxFormulaType") = Val(sSubArr(3))
                    dr(0).Item("TaxFormulaValue") = Val(sSubArr(4))
                    dr(0).Item("TaxCalculateValue") = Val(sSubArr(5))
                    dr(0).Item("recEnable") = Val(sSubArr(0))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If


            Next

            Return blnDirty
        End Function

        Private Function Get_TermsAndConditions(ByVal strpRowIDHdr As String) As Boolean
            Dim A As Integer
            Dim sTAC_Str, sMainArr(), sSubArr(), sRow_ID As String
            Dim dr(), Ndr As DataRow : Dim blnDirty As Boolean

            sTAC_Str = "" : sTAC_Str = Trim(Request("hdSave_" & sTermsAndConditions & ""))
            If sTAC_Str = "" Then Return False

            sMainArr = Split(sTAC_Str, "|")
            For A = 0 To sMainArr.Length - 1
                If sMainArr(A) = "" Then Continue For
                sSubArr = sMainArr(A).Split("~")
                If sSubArr.Length < 3 Then Continue For
                sRow_ID = Trim(sSubArr(1))
                sRow_ID = IIf(sRow_ID = "", "N", sRow_ID)
                dr = dt_TermsAndConditions.Select("Row_ID = '" & Trim(sRow_ID) & "'")
                If dr.Length < 1 Then
                    Ndr = dt_TermsAndConditions.NewRow()
                    Ndr("Row_ID") = ""
                    Ndr("VPOHdr_ID") = strpRowIDHdr
                    Ndr("TermACond_ID") = Trim(sSubArr(2))
                    Ndr("SeqNo") = A + 1
                    Ndr("recEnable") = Val(sSubArr(0))
                    Ndr("recDirty") = 1
                    dt_TermsAndConditions.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = A + 1
                    dr(0).Item("recEnable") = Val(sSubArr(0))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If


            Next

            Return blnDirty
        End Function
#End Region

#Region "VPO_11 Get & Save "

#Region "Save Data 11"
        Private Function Save_Material(ByVal strpRowHdr_ID As String) As Boolean
            Dim i, IsSelected As Integer
            Dim strQry, strMat_pRowID, sPRowFlag As String

            For i = 0 To dtVPODtl.Rows.Count - 1
                If dtVPODtl.Rows(i).Item("recDirty") < 1 Then Continue For
                IsSelected = Val(dtVPODtl.Rows(i).Item("recEnable"))
                sPRowFlag = Trim(dtVPODtl.Rows(i).Item("pRowID"))
                'sPRowFlag = IIf(sPRowFlag = "", "NEW", sPRowFlag)

                If sPRowFlag.Substring(0, 3) = "NEW" And IsSelected = 1 Then
                    strMat_pRowID = CommonFxn.GenerateNewID("VPOItemDtl")
                    strQry = "Insert into VPOItemDtl (pRowID, LocID,VPOHdrID, ItemID, Unit,PurUnit, " & _
                  " ColorID, SizeID,ItemPrice,OrderQty,TAmount,DelvPlace,DelvDate,IsGSMApplicable,GSM,AddOn,QtySet,IssueFrom,Status,Remarks,IssueQty, recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                  " Values( '" & strMat_pRowID & "', " & _
                  " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                  " '" & strpRowHdr_ID & "'," & _
                  " '" & Trim(dtVPODtl.Rows(i).Item("ItemID")) & "', " & _
                  " '" & Trim(dtVPODtl.Rows(i).Item("Mat_CUnitID")) & "', " & _
                  " '" & Trim(dtVPODtl.Rows(i).Item("PurUnit")) & "', " & _
                  " '" & Trim(dtVPODtl.Rows(i).Item("Mat_ColorID")) & "', " & _
                  " '" & Trim(dtVPODtl.Rows(i).Item("Mat_Width")) & "', " & _
                  " " & Val(dtVPODtl.Rows(i).Item("ItemPrice")) & ", " & _
                  " " & Val(dtVPODtl.Rows(i).Item("OrderQty")) & ", " & _
                  " " & Val(dtVPODtl.Rows(i).Item("TotalAmount")) & ", " & _
                  " '" & Trim(dtVPODtl.Rows(i).Item("Mat_DPlaceID")) & "', " & _
                  " " & IIf(Trim(dtVPODtl.Rows(i).Item("Mat_DelvDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(dtVPODtl.Rows(i).Item("Mat_DelvDate")), "Null") & ", " & _
                  " " & Val(dtVPODtl.Rows(i).Item("IsGSMApplicable")) & ", " & _
                  " '" & Trim(dtVPODtl.Rows(i).Item("GSM")) & "', " & _
                  " '" & dtVPODtl.Rows(i).Item("Mat_AddOn") & "', " & _
                  " 1,'','00','',0,1,1, getDate()," & _
                  " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Supplier Material Detail!")
                        Return False
                    End If


                    'Raw Material Insert Update
                    If strVPOTypeID = "11" Then
                        If Not Save_RawMaterial(strpRowHdr_ID, sPRowFlag, strMat_pRowID, 0) Then
                            Return False
                        End If

                        If Not Save_MatMRpRef(strpRowHdr_ID, sPRowFlag, strMat_pRowID, 0) Then
                            Return False
                        End If

                    End If
                    'Raw Material Insert Update

                Else

                    strMat_pRowID = Trim(dtVPODtl.Rows(i).Item("pRowID"))

                    If IsSelected = 1 Then


                        strQry = "Update VPOItemDtl Set " & _
                            " ColorID = '" & Trim(dtVPODtl.Rows(i).Item("Mat_ColorID")) & "', " & _
                            " SizeID = '" & Trim(dtVPODtl.Rows(i).Item("Mat_Width")) & "', " & _
                            " AddOn = '" & Trim(dtVPODtl.Rows(i).Item("Mat_AddOn")) & "', " & _
                            " Unit = '" & Trim(dtVPODtl.Rows(i).Item("Mat_CUnitID")) & "', " & _
                            " PurUnit = '" & Trim(dtVPODtl.Rows(i).Item("PurUnit")) & "', " & _
                            " ItemPrice = " & Val(dtVPODtl.Rows(i).Item("ItemPrice")) & ", " & _
                            " OrderQty = " & Val(dtVPODtl.Rows(i).Item("OrderQty")) & ", " & _
                            " TAmount = " & Val(dtVPODtl.Rows(i).Item("TotalAmount")) & ", " & _
                            " DelvPlace = '" & Trim(dtVPODtl.Rows(i).Item("Mat_DPlaceID")) & "', " & _
                            " IsGSMApplicable = " & Val(dtVPODtl.Rows(i).Item("IsGSMApplicable")) & ", " & _
                            " GSM = '" & Trim(dtVPODtl.Rows(i).Item("GSM")) & "', " & _
                            " DelvDate = " & IIf(Trim(dtVPODtl.Rows(i).Item("Mat_DelvDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(dtVPODtl.Rows(i).Item("Mat_DelvDate")), "Null") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOHdrID,'') = '" & strpRowHdr_ID & "'" & _
                            " And pRowID ='" & strMat_pRowID & "' "


                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Material Detail!")
                            Return False
                        End If

                        'Raw Material Insert Update
                        If strVPOTypeID = "11" Then
                            If Not Save_RawMaterial(strpRowHdr_ID, sPRowFlag, strMat_pRowID, 1) Then
                                Return False
                            End If

                            If Not Save_MatMRpRef(strpRowHdr_ID, sPRowFlag, strMat_pRowID, 0) Then
                                Return False
                            End If

                        End If
                        'Raw Material Insert Update

                    Else

                        strQry = "Delete From VPOMRPRef Where  Isnull(VPOItemDtlID,'')='" & strMat_pRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        End If

                        strQry = "Delete From VPOItemProcess Where  Isnull(VPOItemDtlID,'')='" & strMat_pRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        End If

                        strQry = "Delete From VPORawMaterial Where  Isnull(VPOItemDtlID,'')='" & strMat_pRowID & "'"
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        End If

                        strQry = "Delete From VPOItemDtl " & _
                           " Where Isnull(VPOHdrID,'') = '" & strpRowHdr_ID & "'" & _
                           " And pRowID ='" & strMat_pRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Material Detail!")
                            Return False
                        End If


                    End If



                End If


            Next
            Return True
        End Function

        Private Function Save_MatMRpRef(ByVal sVPOHdrID As String, ByVal sVPODtl_TempID As String, ByVal sVPODtl_ID As String, ByVal sQueryTypeFlag As Integer) As Boolean
            Dim i, IsSelected, InsertUpdateFlag As Integer
            Dim strQry, sRMat_RowID, sRMat_Temp_RowID As String
            Dim dr_MRP() As DataRow
            dr_MRP = dt_Mat_MRPRef.Select("VPOItemDtlID='" & sVPODtl_TempID & "'")
            For i = 0 To dr_MRP.Length - 1
                IsSelected = Val(dr_MRP(i).Item("IsSelected"))
                InsertUpdateFlag = Val(dr_MRP(i).Item("InsertUpdateFlag"))
                sRMat_Temp_RowID = Trim(dr_MRP(i).Item("MRPRef_RowID"))
                If InsertUpdateFlag = 1 And IsSelected = 1 Then
                    sRMat_RowID = CommonFxn.GenerateNewID("VPOMRPRef")
                    strQry = "Insert into VPOMRPRef (pRowID, LocID, VPOItemDtlID, SeqNo, " & _
                            " MRPCostSheetID, AddOnInfo,MaterialQty,ComponentType, recDirty, recEnable, recAddDt, recUser, recAddUser,recDt, ActualRefQty) " & _
                            " Values( '" & sRMat_RowID & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                            " '" & sVPODtl_ID & "'," & _
                            " 0, " & _
                            " '" & dr_MRP(i).Item("CS_RowID") & "', " & _
                            " '" & dr_MRP(i).Item("AddOnInfo") & "', " & _
                            " " & Val(dr_MRP(i).Item("Ref_Qty")) & ", " & _
                            " 1,1, 1, getDate()," & _
                            " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate()," & _
                            " " & dr_MRP(i).Item("ActualRefQty") & _
                            " )"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert MRP Ref!")
                        Return False
                    End If
                Else
                    sRMat_Temp_RowID = Trim(dr_MRP(i).Item("MRPRef_RowID"))

                    If IsSelected = 1 Then
                        strQry = "Update VPOMRPRef Set " & _
                       " AddOnInfo = '" & dr_MRP(i).Item("AddOnInfo") & "', " & _
                       " MaterialQty = " & Val(dr_MRP(i).Item("Ref_Qty")) & ", " & _
                       " recEnable=1, recDirty=1,ComponentType=2, recDt=getdate(), recUser='" & CommonFxn.User.ID & "', " & _
                       " ActualRefQty = " & dr_MRP(i).Item("ActualRefQty") & _
                       " Where  pRowID ='" & Trim(sRMat_Temp_RowID) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update MRP Ref!")
                            Return False
                        End If
                    Else
                        strQry = "Delete From VPOMRPRef Where pRowID='" & sRMat_Temp_RowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not Delete MRP Ref!")
                            Return False
                        End If
                    End If

                End If
            Next

            Return True
        End Function

        Private Function Save_RawMaterial(ByVal sVPOHdrID As String, ByVal sVPODtl_TempID As String, ByVal sVPODtl_ID As String, ByVal sQueryTypeFlag As Integer) As Boolean
            Dim i, IsSelected, InsertUpdateFlag As Integer
            Dim strQry, sRMat_RowID, sRMat_Temp_RowID As String
            Dim dr_RM() As DataRow

            dr_RM = dt_RawMaterial.Select("VPOItemDtlID='" & sVPODtl_TempID & "'")

            For i = 0 To dr_RM.Length - 1
                IsSelected = Val(dr_RM(i).Item("recEnable"))
                InsertUpdateFlag = Val(dr_RM(i).Item("InsertUpdateFlag"))
                sRMat_Temp_RowID = Trim(dr_RM(i).Item("pRowID"))

                If InsertUpdateFlag = 1 And IsSelected = 1 Then
                    sRMat_RowID = CommonFxn.GenerateNewID("VPORawMaterial")
                    strQry = "Insert into VPORawMaterial (pRowID, LocID,VPOItemDtlID, SNo, RMaterialID,CUnitID,PUnitID,ColorID,Width,QtyCalType,QtyCalValue,TQty, " & _
                  " IssueQty, IssuePlaceID,IssueDate,recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                  " Values( '" & sRMat_RowID & "', " & _
                  " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                  " '" & sVPODtl_ID & "'," & _
                  " " & Val(dr_RM(i).Item("SNo")) & ", " & _
                  " '" & Trim(dr_RM(i).Item("RMaterialID")) & "', " & _
                  " '" & Trim(dr_RM(i).Item("CUnitID")) & "', " & _
                  " '" & Trim(dr_RM(i).Item("PUnitID")) & "', " & _
                  " '" & Trim(dr_RM(i).Item("ColorID")) & "', " & _
                  " '" & Trim(dr_RM(i).Item("Width")) & "', " & _
                  " " & Val(dr_RM(i).Item("QtyCalType")) & ", " & _
                  " " & Val(dr_RM(i).Item("QtyCalValue")) & ", " & _
                  " " & Val(dr_RM(i).Item("TQty")) & ", " & _
                  " " & Val(dr_RM(i).Item("IssueQty")) & ", " & _
                  " '" & Trim(dr_RM(i).Item("IssuePlaceID")) & "', " & _
                  " " & IIf(Trim(dr_RM(i).Item("IssueDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(dr_RM(i).Item("IssueDate")), "Null") & ", " & _
                  " 1,1, getDate()," & _
                  " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Raw Material Detail!")
                        Return False
                    End If

                    If Not Save_RM_Process(sVPOHdrID, sVPODtl_TempID, sVPODtl_ID, sRMat_Temp_RowID, sRMat_RowID, 0) Then
                        ErrorCode2Msg("Could not insert Process Detail!")
                        Return False
                    End If

                Else
                    sRMat_RowID = Trim(dr_RM(i).Item("pRowID"))
                    If IsSelected = 1 Then
                        strQry = "Update VPORawMaterial Set " & _
                            " CUnitID = '" & Trim(dr_RM(i).Item("CUnitID")) & "', " & _
                            " PUnitID = '" & Trim(dr_RM(i).Item("PUnitID")) & "', " & _
                            " ColorID = '" & Trim(dr_RM(i).Item("ColorID")) & "', " & _
                            " Width = '" & Trim(dr_RM(i).Item("Width")) & "', " & _
                            " QtyCalType = " & Val(dr_RM(i).Item("QtyCalType")) & ", " & _
                            " QtyCalValue = " & Val(dr_RM(i).Item("QtyCalValue")) & ", " & _
                            " TQty = " & Val(dr_RM(i).Item("TQty")) & ", " & _
                            " IssueQty = " & Val(dr_RM(i).Item("IssueQty")) & ", " & _
                            " IssuePlaceID = '" & Trim(dr_RM(i).Item("IssuePlaceID")) & "', " & _
                            " IssueDate = " & IIf(Trim(dr_RM(i).Item("IssueDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(dr_RM(i).Item("IssueDate")), "Null") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOItemDtlID,'') = '" & sVPODtl_ID & "'" & _
                            " And pRowID ='" & sRMat_RowID & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Raw Material Detail!")
                            Return False
                        End If

                        If Not Save_RM_Process(sVPOHdrID, sVPODtl_TempID, sVPODtl_ID, sRMat_Temp_RowID, sRMat_RowID, 0) Then
                            ErrorCode2Msg("Could not update Process Detail!")
                            Return False
                        End If

                    Else

                        strQry = "Delete From VPOItemProcess Where  Isnull(VPORawMatID,'')='" & sRMat_RowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        End If

                        strQry = "Delete From VPORawMaterial " & _
                           " Where Isnull(VPOItemDtlID,'') = '" & sVPODtl_ID & "'" & _
                           " And pRowID ='" & sRMat_RowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Raw Material Detail!")
                            Return False
                        End If


                    End If



                End If


            Next
            Return True
        End Function

        Private Function Save_RM_Process(ByVal sVPOHdrID As String, ByVal sVPODtl_TempID As String, ByVal sVPODtl_ID As String, ByVal sVPO_RM_TempID As String, ByVal sVPO_RM_ID As String, ByVal sQueryTypeFlag As Integer) As Boolean
            Dim i, IsSelected, InsertUpdateFlag As Integer
            Dim strQry, sRMat_PR_RowID As String
            Dim dr_RM_PR() As DataRow

            dr_RM_PR = dt_RMat_Process.Select(" VPORawMatID='" & sVPO_RM_TempID & "'")

            For i = 0 To dr_RM_PR.Length - 1
                IsSelected = Val(dr_RM_PR(i).Item("IsSelected"))
                InsertUpdateFlag = Val(dr_RM_PR(i).Item("InsertUpdateFlag"))
                If InsertUpdateFlag = 1 And IsSelected = 1 Then
                    sRMat_PR_RowID = CommonFxn.GenerateNewID("VPOItemProcess")
                    strQry = "Insert into VPOItemProcess(pRowID, LocID,VPOItemDtlID,VPORawMatID, SeqNo, ProcessID,AddOnInfo,Rate,WastePage,TotalValue,MRPRefRate,MRPRefWastePage,Remarks, " & _
                  "recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                  " Values( '" & sRMat_PR_RowID & "', " & _
                  " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                  " '" & sVPODtl_ID & "'," & _
                  " '" & sVPO_RM_ID & "', " & _
                  " " & Val(dr_RM_PR(i).Item("SeqNo")) & ", " & _
                  " '" & Trim(dr_RM_PR(i).Item("ProcessID")) & "', " & _
                  " '" & Trim(dr_RM_PR(i).Item("AddOnInfo")) & "', " & _
                  " " & Val(dr_RM_PR(i).Item("Rate")) & ", " & _
                  " " & Val(dr_RM_PR(i).Item("WastePage")) & ", " & _
                  " " & Val(dr_RM_PR(i).Item("TotalValue")) & ", " & _
                  " " & Val(dr_RM_PR(i).Item("MRPRefRate")) & ", " & _
                  " " & Val(dr_RM_PR(i).Item("MRPRefWastePage")) & ", " & _
                  " '', " & _
                  " 1,1, getDate()," & _
                  " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Raw Material Detail!")
                        Return False
                    End If

                Else
                    sRMat_PR_RowID = Trim(dr_RM_PR(i).Item("pRowID"))
                    If IsSelected = 1 Then
                        strQry = "Update VPOItemProcess Set " & _
                            " AddOnInfo = '" & Trim(dr_RM_PR(i).Item("AddOnInfo")) & "', " & _
                            " WastePage = " & Val(dr_RM_PR(i).Item("WastePage")) & ", " & _
                            " TotalValue = " & Val(dr_RM_PR(i).Item("TotalValue")) & ", " & _
                            " MRPRefRate = " & Val(dr_RM_PR(i).Item("MRPRefRate")) & ", " & _
                            " MRPRefWastePage = " & Val(dr_RM_PR(i).Item("MRPRefWastePage")) & ", " & _
                            " Rate = " & Val(dr_RM_PR(i).Item("Rate")) & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOItemDtlID,'') = '" & sVPODtl_ID & "'" & _
                            " And pRowID ='" & sRMat_PR_RowID & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Raw Material Detail!")
                            Return False
                        End If

                    Else

                        strQry = "Delete From VPOItemProcess " & _
                           " Where Isnull(VPOItemDtlID,'') = '" & sVPODtl_ID & "'" & _
                           " And pRowID ='" & sRMat_PR_RowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Raw Material Detail!")
                            Return False
                        End If


                    End If



                End If


            Next
            Return True
        End Function
#End Region

#Region "Get Data 11"
        Private Function Get_Material() As Boolean
            Dim i, RW_RowNo As Integer
            Dim strMat_01_List, arrTemp(), arrVal(), spRowID As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean
            strMat_01_List = Trim(Request("hdVPOSave"))

            If Trim(strMat_01_List) = "" Then Return False
            arrTemp = Split(strMat_01_List, "[!!]")
            If IsNothing(arrTemp) Then Return False
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                If Trim(arrVal(0)) = "" Then Continue For
                spRowID = Trim(arrVal(1))
                If spRowID <> "" And spRowID.Length > 8 Then
                    dr = dtVPODtl.Select("pRowID = '" & spRowID & "'")
                Else
                    dr = dtVPODtl.Select("pRowID = ''")
                End If
                If dr.Length < 1 Then
                    Ndr = dtVPODtl.NewRow()
                    Ndr("SNo") = i + 1
                    Ndr("recEnable") = Val(arrVal(0))

                    Ndr("pRowID") = "NEW" & i

                    Ndr("ItemID") = Trim(arrVal(2))
                    Ndr("Mat_AddOn") = Trim(arrVal(3))
                    Ndr("Mat_ColorID") = Trim(arrVal(6))
                    Ndr("Mat_Width") = Trim(arrVal(7))

                    Ndr("Mat_CUnitID") = Trim(arrVal(8))
                    Ndr("PurUnit") = Trim(arrVal(9))
                    Ndr("OrderQty") = Val(arrVal(10))


                    Ndr("Mat_DPlaceID") = IIf(Trim(arrVal(11)) <> "", Trim(arrVal(11)), Trim(dtHdr.Rows(0).Item("DelvPlace")))
                    Ndr("Mat_DelvDate") = IIf(Trim(arrVal(12)) <> "", Trim(arrVal(12)), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")))

                    Ndr("recDirty") = 1


                    Ndr("ItemPrice") = Val(arrVal(13))
                    Ndr("TotalAmount") = Val(arrVal(14))


                    Ndr("IsGSMApplicable") = Val(arrVal(15))
                    Ndr("GSM") = Val(arrVal(16))

                    Ndr("MRPRef") = Trim(arrVal(17))

                    If strVPOTypeID = "11" Then
                        RW_RowNo = Val(arrVal(17))
                        Get_RawMaterial(RW_RowNo, "NEW" & i)
                        Get_MRPRef(Trim(arrVal(18)), "NEW" & i)
                    End If


                    dtVPODtl.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SNo") = i + 1
                    dr(0).Item("Mat_AddOn") = Trim(arrVal(3))
                    dr(0).Item("Mat_ColorID") = Trim(arrVal(6))
                    dr(0).Item("Mat_Width") = Trim(arrVal(7))
                    dr(0).Item("Mat_CUnitID") = Trim(arrVal(8))
                    dr(0).Item("PurUnit") = Trim(arrVal(9))
                    dr(0).Item("OrderQty") = Val(arrVal(10))

                    dr(0).Item("Mat_DPlaceID") = IIf(Trim(arrVal(11)) <> "", Trim(arrVal(11)), Trim(dtHdr.Rows(0).Item("DelvPlace")))
                    dr(0).Item("Mat_DelvDate") = IIf(Trim(arrVal(12)) <> "", Trim(arrVal(12)), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")))

                    dr(0).Item("recEnable") = Val(arrVal(0))
                    dr(0).Item("recDirty") = 1

                    dr(0).Item("ItemPrice") = Val(arrVal(13))
                    dr(0).Item("TotalAmount") = Val(arrVal(14))

                    dr(0).Item("IsGSMApplicable") = Val(arrVal(15))
                    dr(0).Item("GSM") = Val(arrVal(16))

                    dr(0).Item("MRPRef") = Trim(arrVal(17))
                    If strVPOTypeID = "11" Then
                        RW_RowNo = Val(arrVal(17))
                        Get_RawMaterial(RW_RowNo, spRowID)
                        Get_MRPRef(Trim(arrVal(18)), spRowID)
                    End If
                    blnDirty = True
                End If

            Next
            Return blnDirty
        End Function

        Private Function Get_RawMaterial(ByVal iRowNo As Integer, ByVal strItemDtl_RowID As String) As Boolean
            Dim dr_RMat(), Ndr_RMat As DataRow
            Dim blnDirty As Boolean
            Dim strMainString, sRMat_RowID, sMainArray(), sSubArray(), sRM_PR_List As String
            Dim IsSelected As Integer
            strMainString = Trim(Request("hdRMat_Save_" & iRowNo))
            If strMainString = "" Then Return True
            sMainArray = strMainString.Split("|")
            If sMainArray.Length < 1 Then Return True

            For M = 0 To sMainArray.Length - 1
                sSubArray = sMainArray(M).Split("~")
                If sSubArray.Length < 11 Then Continue For
                IsSelected = Val(sSubArray(0))
                sRMat_RowID = Trim(sSubArray(1))
                dr_RMat = dt_RawMaterial.Select("pRowID = '" & sRMat_RowID & "'")
                If dr_RMat.Length < 1 Then
                    Ndr_RMat = dt_RawMaterial.NewRow()
                    Ndr_RMat("SNo") = M + 1
                    Ndr_RMat("recEnable") = Val(sSubArray(0))
                    Ndr_RMat("pRowID") = "RMAT" & M

                    Ndr_RMat("VPOItemDtlID") = strItemDtl_RowID

                    Ndr_RMat("RMaterialID") = Trim(sSubArray(2))

                    Ndr_RMat("IsColor") = Val(sSubArray(3))
                    Ndr_RMat("IsSize") = Val(sSubArray(4))

                    Ndr_RMat("ColorID") = Trim(sSubArray(5))
                    Ndr_RMat("Width") = Trim(sSubArray(6))

                    Ndr_RMat("CUnitID") = Trim(sSubArray(7))
                    Ndr_RMat("PUnitID") = ""

                    Ndr_RMat("QtyCalType") = Val(sSubArray(8))
                    Ndr_RMat("QtyCalValue") = Val(sSubArray(9))
                    Ndr_RMat("TQty") = Val(sSubArray(10))
                    Ndr_RMat("IssueQty") = Val(sSubArray(11))

                    Ndr_RMat("IssuePlaceID") = Trim(sSubArray(12))


                    If Trim(sSubArray(13)) = "" Then Ndr_RMat("IssueDate") = Format(Now, "dd/MMM/yyyy") Else Ndr_RMat("IssueDate") = Trim(sSubArray(13))
                    'Ndr_RMat("PUnitID") = Trim(sSubArray(5))
                    'Ndr_RMat("ColorDS") = Trim(sSubArray(8))
                    Ndr_RMat("InsertUpdateFlag") = 1

                    sRM_PR_List = Trim(sSubArray(14))
                    Get_RM_Process(sRM_PR_List, strItemDtl_RowID, "RMAT" & M)

                    dt_RawMaterial.Rows.Add(Ndr_RMat)
                    blnDirty = True
                Else
                    dr_RMat(0).Item("SNo") = M + 1
                    dr_RMat(0).Item("VPOItemDtlID") = strItemDtl_RowID
                    dr_RMat(0).Item("recEnable") = Val(sSubArray(0))
                    dr_RMat(0).Item("IsColor") = Val(sSubArray(3))
                    dr_RMat(0).Item("IsSize") = Val(sSubArray(4))

                    dr_RMat(0).Item("ColorID") = Trim(sSubArray(5))
                    dr_RMat(0).Item("Width") = Trim(sSubArray(6))

                    dr_RMat(0).Item("CUnitID") = Trim(sSubArray(7))
                    dr_RMat(0).Item("PUnitID") = ""

                    dr_RMat(0).Item("QtyCalType") = Val(sSubArray(8))
                    dr_RMat(0).Item("QtyCalValue") = Val(sSubArray(9))
                    dr_RMat(0).Item("TQty") = Val(sSubArray(10))
                    dr_RMat(0).Item("IssueQty") = Val(sSubArray(11))

                    dr_RMat(0).Item("IssuePlaceID") = Trim(sSubArray(12))


                    If Trim(sSubArray(13)) = "" Then dr_RMat(0).Item("IssueDate") = Format(Now, "dd/MMM/yyyy") Else dr_RMat(0).Item("IssueDate") = Trim(sSubArray(13))

                    sRM_PR_List = Trim(sSubArray(14))
                    Get_RM_Process(sRM_PR_List, strItemDtl_RowID, sRMat_RowID)
                End If

            Next

            Return blnDirty
        End Function

        Private Function Get_RM_Process(ByVal sRMat_PRList As String, ByVal sMat_RowID As String, ByVal sRMat_RowID As String) As Boolean
            Dim dr_RMat_PR(), Ndr_RMat_PR As DataRow
            Dim blnDirty As Boolean
            Dim sMainArray(), sSubArray(), sRMat_PR_RowID As String
            Dim IsSelected As Integer

            If sRMat_PRList = "" Then Return True
            sMainArray = sRMat_PRList.Split("!")
            If sMainArray.Length < 1 Then Return True

            For M = 0 To sMainArray.Length - 1
                sSubArray = sMainArray(M).Split("^")
                If sSubArray.Length < 6 Then Continue For
                IsSelected = Val(sSubArray(0))
                sRMat_PR_RowID = Trim(sSubArray(1))
                dr_RMat_PR = dt_RMat_Process.Select("pRowID = '" & sRMat_PR_RowID & "' And VPORawMatID = '" & sRMat_RowID & "'")
                If dr_RMat_PR.Length < 1 Then
                    Ndr_RMat_PR = dt_RMat_Process.NewRow()
                    Ndr_RMat_PR("SeqNo") = M + 1
                    Ndr_RMat_PR("IsSelected") = IsSelected
                    Ndr_RMat_PR("pRowID") = "PR" & M

                    Ndr_RMat_PR("VPOItemDtlID") = sMat_RowID
                    Ndr_RMat_PR("VPORawMatID") = sRMat_RowID
                    Ndr_RMat_PR("ProcessID") = Trim(sSubArray(2))
                    Ndr_RMat_PR("AddOnInfo") = Trim(sSubArray(3))
                    Ndr_RMat_PR("WastePage") = Val(sSubArray(4))
                    Ndr_RMat_PR("Rate") = Val(sSubArray(5))
                    Ndr_RMat_PR("TotalValue") = Val(sSubArray(6))

                    Ndr_RMat_PR("MRPRefRate") = Val(sSubArray(7))
                    Ndr_RMat_PR("MRPRefWastePage") = Val(sSubArray(8))

                    Ndr_RMat_PR("InsertUpdateFlag") = 1
                    dt_RMat_Process.Rows.Add(Ndr_RMat_PR)
                    blnDirty = True
                Else
                    dr_RMat_PR(0).Item("SeqNo") = M + 1
                    dr_RMat_PR(0).Item("IsSelected") = IsSelected
                    dr_RMat_PR(0).Item("VPOItemDtlID") = sMat_RowID
                    dr_RMat_PR(0).Item("VPORawMatID") = sRMat_RowID
                    dr_RMat_PR(0).Item("AddOnInfo") = Trim(sSubArray(3))
                    dr_RMat_PR(0).Item("WastePage") = Val(sSubArray(4))
                    dr_RMat_PR(0).Item("Rate") = Val(sSubArray(5))
                    dr_RMat_PR(0).Item("TotalValue") = Val(sSubArray(6))

                    dr_RMat_PR(0).Item("MRPRefRate") = Val(sSubArray(7))
                    dr_RMat_PR(0).Item("MRPRefWastePage") = Val(sSubArray(8))

                    blnDirty = True
                End If

            Next

            Return blnDirty
        End Function

        Private Function Get_MRPRef(ByVal sRMat_MRPString As String, ByVal sMat_RowID As String) As Boolean
            Dim blnDirty As Boolean
            Dim dr_MRPRef(), Ndr_MRPRef As DataRow
            Dim sMainArray(), sSubArray(), sMRP_RowID As String
            If sRMat_MRPString = "" Then Return True
            sMainArray = sRMat_MRPString.Split("!")
            If sMainArray.Length < 1 Then Return True
            For M = 0 To sMainArray.Length - 1
                sSubArray = sMainArray(M).Split("^")
                If sSubArray.Length < 5 Then Continue For

                sMRP_RowID = Trim(sSubArray(1))

                dr_MRPRef = dt_Mat_MRPRef.Select("MRPRef_RowID = '" & sMRP_RowID & "' ")
                If dr_MRPRef.Length < 1 Then
                    Ndr_MRPRef = dt_Mat_MRPRef.NewRow()
                    Ndr_MRPRef("IsSelected") = Val(sSubArray(0))
                    Ndr_MRPRef("MRPRef_RowID") = "MRP" & M
                    Ndr_MRPRef("VPOItemDtlID") = sMat_RowID
                    Ndr_MRPRef("CS_RowID") = Trim(sSubArray(2))
                    Ndr_MRPRef("MRPNo") = Trim(sSubArray(3))
                    Ndr_MRPRef("AddOnInfo") = ""
                    Ndr_MRPRef("Ref_Qty") = Val(sSubArray(4))
                    Ndr_MRPRef("InsertUpdateFlag") = 1
                    Ndr_MRPRef("ActualRefQty") = Val(sSubArray(5))
                    dt_Mat_MRPRef.Rows.Add(Ndr_MRPRef)
                    blnDirty = True
                Else
                    dr_MRPRef(0).Item("SeqNo") = M + 1
                    dr_MRPRef(0).Item("IsSelected") = Val(sSubArray(0))
                    dr_MRPRef(0).Item("VPOItemDtlID") = sMat_RowID
                    dr_MRPRef(0).Item("CS_RowID") = Trim(sSubArray(2))
                    dr_MRPRef(0).Item("AddOnInfo") = ""
                    dr_MRPRef(0).Item("Ref_Qty") = Val(sSubArray(4))
                    dr_MRPRef(0).Item("ActualRefQty") = Val(sSubArray(5))
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
#End Region

#End Region

#Region "VPO_01 Get & Save "
        Private Function Get_Material_01() As Boolean
            Dim i As Integer
            Dim strMat_01_List, arrTemp(), arrVal(), spRowID As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean
            strMat_01_List = Trim(Request("hdVPOSave"))

            If Trim(strMat_01_List) = "" Then Return False
            arrTemp = Split(strMat_01_List, "[!!]")
            If IsNothing(arrTemp) Then Return False
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                If Trim(arrVal(0)) = "" Then Continue For
                spRowID = Trim(arrVal(0))
                If spRowID <> "N" And spRowID.Length > 8 Then
                    dr = dtVPODtl.Select("pRowID = '" & spRowID & "'")
                Else
                    dr = dtVPODtl.Select("pRowID = ''")
                End If


                If dr.Length < 1 And (spRowID = "N" Or spRowID = "") Then
                    Ndr = dtVPODtl.NewRow()
                    Ndr("SNo") = i + 1
                    Ndr("pRowID") = Trim(arrVal(0))
                    Ndr("ItemID") = Trim(arrVal(1))
                    Ndr("Mat_AddOn") = Trim(arrVal(2))
                    Ndr("Mat_ColorID") = Trim(arrVal(3))
                    Ndr("Mat_Width") = Trim(arrVal(4))
                    Ndr("Mat_CUnitID") = Trim(arrVal(5))
                    Ndr("PurUnit") = Trim(arrVal(6))
                    Ndr("OrderQty") = Val(arrVal(7))
                    Ndr("ItemPrice") = Val(arrVal(8))
                    Ndr("TotalAmount") = Val(arrVal(9))
                    Ndr("Mat_DPlaceID") = IIf(Trim(arrVal(10)) <> "", Trim(arrVal(10)), Trim(dtHdr.Rows(0).Item("DelvPlace")))
                    Ndr("Mat_DelvDate") = IIf(Trim(arrVal(11)) <> "", Trim(arrVal(11)), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")))
                    Ndr("MRPRef") = Trim(arrVal(12))
                    Ndr("recEnable") = Val(arrVal(13))
                    Ndr("recDirty") = 1
                    dtVPODtl.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SNo") = i + 1
                    dr(0).Item("ItemID") = Trim(arrVal(1))
                    dr(0).Item("Mat_AddOn") = Trim(arrVal(2))
                    dr(0).Item("Mat_ColorID") = Trim(arrVal(3))
                    dr(0).Item("Mat_Width") = Trim(arrVal(4))
                    dr(0).Item("Mat_CUnitID") = Trim(arrVal(5))
                    dr(0).Item("PurUnit") = Trim(arrVal(6))
                    dr(0).Item("OrderQty") = Val(arrVal(7))
                    dr(0).Item("ItemPrice") = Val(arrVal(8))
                    dr(0).Item("TotalAmount") = Val(arrVal(9))
                    dr(0).Item("Mat_DPlaceID") = IIf(Trim(arrVal(10)) <> "", Trim(arrVal(10)), Trim(dtHdr.Rows(0).Item("DelvPlace")))
                    dr(0).Item("Mat_DelvDate") = IIf(Trim(arrVal(11)) <> "", Trim(arrVal(11)), CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")))
                    dr(0).Item("MRPRef") = Trim(arrVal(12))
                    dr(0).Item("recEnable") = Val(arrVal(13))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next

            Return blnDirty
        End Function

        Private Function Save_Material_01(ByVal strpRowHdr_ID As String, ByVal VPODt_Dtl As DataTable) As Boolean
            Dim i As Integer
            Dim strQry, strMat_pRowID, strMRPRef As String

            For i = 0 To VPODt_Dtl.Rows.Count - 1
                If VPODt_Dtl.Rows(i).Item("recDirty") < 1 Then Continue For
                strQry = "Select pRowID From VPOItemDtl " & _
                    " Where pRowID = '" & Trim(VPODt_Dtl.Rows(i).Item("pRowID")) & "' "
                DataSet = CommonFxn.GetData(strQry)

                'MRP ItemID Blank
                If Trim(VPODt_Dtl.Rows(i).Item("ItemID")) = "" Then
                    ErrorCode2Msg("Material Detail Not Exists in MRP!")
                    Return False
                End If
                'MRP ItemID Blank


                If DataSet.Tables(0).Rows.Count < 1 Then
                    If VPODt_Dtl.Rows(i).Item("recEnable") < 1 Then Continue For
                    strMat_pRowID = CommonFxn.GenerateNewID("VPOItemDtl")
                    'insert Material Data
                    strQry = "Insert into VPOItemDtl (pRowID, LocID,VPOHdrID, ItemID, Unit,PurUnit, " & _
                        " ColorID, SizeID,ItemPrice,OrderQty,TAmount,DelvPlace,DelvDate,AddOn,QtySet,IssueFrom,Status,Remarks,IssueQty, recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                        " Values( '" & strMat_pRowID & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowHdr_ID & "'," & _
                        " '" & Trim(VPODt_Dtl.Rows(i).Item("ItemID")) & "', " & _
                        " '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_CUnitID")) & "', " & _
                        " '" & Trim(VPODt_Dtl.Rows(i).Item("PurUnit")) & "', " & _
                        " '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_ColorID")) & "', " & _
                        " '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_Width")) & "', " & _
                        " " & Val(VPODt_Dtl.Rows(i).Item("ItemPrice")) & ", " & _
                        " " & Val(VPODt_Dtl.Rows(i).Item("OrderQty")) & ", " & _
                        " " & Val(VPODt_Dtl.Rows(i).Item("TotalAmount")) & ", " & _
                        " '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_DPlaceID")) & "', " & _
                        " " & IIf(Trim(VPODt_Dtl.Rows(i).Item("Mat_DelvDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(VPODt_Dtl.Rows(i).Item("Mat_DelvDate")), "Null") & ", " & _
                        " '" & VPODt_Dtl.Rows(i).Item("Mat_AddOn") & "', " & _
                        " 1,'','00','',0,1,1, getDate()," & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"
                    'insert Material Data
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Supplier Material Detail!")
                        Return False
                    End If

                    strMRPRef = Trim(VPODt_Dtl.Rows(i).Item("MRPRef"))

                    If Not Save_MatMRPRef_01(0, strMat_pRowID, strMRPRef) Then
                        ErrorCode2Msg("Material MRP Ref Not Insert!")
                        Return False
                    End If

                Else
                    If VPODt_Dtl.Rows(i).Item("recEnable") = 1 Then

                        strMat_pRowID = Trim(VPODt_Dtl.Rows(i).Item("pRowID"))
                        strQry = "Update VPOItemDtl Set " & _
                            " ColorID = '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_ColorID")) & "', " & _
                            " SizeID = '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_Width")) & "', " & _
                            " AddOn = '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_AddOn")) & "', " & _
                            " PurUnit = '" & Trim(VPODt_Dtl.Rows(i).Item("PurUnit")) & "', " & _
                            " ItemPrice = " & Val(VPODt_Dtl.Rows(i).Item("ItemPrice")) & ", " & _
                            " OrderQty = " & Val(VPODt_Dtl.Rows(i).Item("OrderQty")) & ", " & _
                            " TAmount = " & Val(VPODt_Dtl.Rows(i).Item("TotalAmount")) & ", " & _
                            " DelvPlace = '" & Trim(VPODt_Dtl.Rows(i).Item("Mat_DPlaceID")) & "', " & _
                            " DelvDate = " & IIf(Trim(VPODt_Dtl.Rows(i).Item("Mat_DelvDate")) <> "", CommonFxn.DateCheck.GetStr2DateToSave(VPODt_Dtl.Rows(i).Item("Mat_DelvDate")), "Null") & ", " & _
                            " recEnable=1, recDirty=1,recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOHdrID,'') = '" & strpRowHdr_ID & "'" & _
                            " And pRowID ='" & strMat_pRowID & "' "


                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Material Detail!")
                            Return False
                        End If

                        strMRPRef = Trim(VPODt_Dtl.Rows(i).Item("MRPRef"))

                        If Not Save_MatMRPRef_01(0, strMat_pRowID, strMRPRef) Then
                            ErrorCode2Msg("Material MRP Ref Not Insert Update!")
                            Return False
                        End If

                    Else
                        strMat_pRowID = Trim(VPODt_Dtl.Rows(i).Item("pRowID"))
                        strMRPRef = Trim(VPODt_Dtl.Rows(i).Item("MRPRef"))

                        If Not Save_MatMRPRef_01(1, strMat_pRowID, strMRPRef) Then
                            ErrorCode2Msg("Material MRP Ref not Delete!")
                            Return False
                        End If


                        strQry = "Delete From VPOItemDtl " & _
                            " Where Isnull(VPOHdrID,'') = '" & strpRowHdr_ID & "'" & _
                            " And pRowID ='" & strMat_pRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Material Detail!")
                            Return False
                        End If





                    End If
                End If
            Next
            Return True
        End Function

        Private Function Save_MatMRPRef_01(ByVal iType As Integer, ByVal sVPODtlID As String, ByVal sMRPStr As String) As Boolean
            Dim MRP_Arr(), SubString(), NewpRowID, MRPRawMaterialID, sCSID As String
            Dim IsSelected, iMatType As Integer
            MRP_Arr = Split(sMRPStr, "!")
            For i = 0 To MRP_Arr.Length - 1
                MRPRawMaterialID = ""
                If Trim(MRP_Arr(i)) <> "" Then
                    SubString = Split(Trim(MRP_Arr(i)), "^")
                    If SubString.Length < 7 Then Continue For
                    If Trim(SubString(1)) = "" Then Continue For

                    iMatType = Val(SubString(0))
                    MRPRawMaterialID = Trim(SubString(2))
                    sCSID = Trim(SubString(1))
                    IsSelected = Val(SubString(5))
                    strQry = "Select pRowID From VPOMRPRef " & _
                   " Where Isnull(MRPCostSheetID,'') = '" & sCSID & "' And Isnull(VPOItemDtlID,'')='" & sVPODtlID & "' "
                    If iMatType > 0 Then
                        strQry &= " And MRPRawMaterialID='" & MRPRawMaterialID & "' And MRPRefType=1 "
                    End If
                    DataSet = CommonFxn.GetData(strQry)

                    If DataSet.Tables(0).Rows.Count < 1 Then
                        'Insert MRP Ref In VPO_01
                        If iType = 0 And IsSelected = 1 Then
                            strQry = "Insert into VPOMRPRef (pRowID, LocID, VPOItemDtlID, SeqNo, " & _
                            " MRPCostSheetID,MaterialQty,Rate,MRPRefType,MRPRawMaterialID,ActualRefQty, AddOnInfo,ComponentType, recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                            " Values( '" & CommonFxn.GenerateNewID("VPOMRPRef") & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                            " '" & sVPODtlID & "'," & _
                            " " & i + 1 & ", " & _
                            " '" & sCSID & "', " & _
                            " " & Val(SubString(3)) & ", " & _
                            " " & Val(SubString(4)) & ", " & _
                            " " & Val(iMatType) & ", " & _
                            " '" & MRPRawMaterialID & "', " & _
                            " " & Val(SubString(7)) & ", " & _
                            " '', " & _
                            " 1,1, 1, getDate()," & _
                            " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not insert MRP Ref!")
                                Return False
                            End If
                        End If
                        'Insert MRP Ref In VPO_01

                    Else
                        NewpRowID = Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))
                        If iType = 0 And IsSelected = 1 Then
                            strQry = "Update VPOMRPRef Set SeqNo = " & i + 1 & ", " & _
                           "ActualRefQty=" & Val(SubString(7)) & "," & _
                           " recEnable=1, recDirty=1,ComponentType=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                           " Where Isnull(VPOItemDtlID,'') = '" & sVPODtlID & "'  And pRowID ='" & Trim(NewpRowID) & "' "

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Update MRP Ref!")
                                Return False
                            End If

                        Else

                            'Delete MRP Ref In VPO_01
                            strQry = "Delete From VPOMRPRef Where Isnull(VPOItemDtlID,'') = '" & sVPODtlID & "' And pRowID ='" & Trim(NewpRowID) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not delete MRP Ref!")
                                Return False
                            End If
                            'Delete MRP Ref In VPO_01

                        End If

                    End If


                End If


            Next


            Return True
        End Function
#End Region

#Region "VPO_31_36 Get & Save"
        Private Function Get_VPOMRPRef_List() As Boolean
            Dim i As Integer
            Dim strMRPRefList, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean
            strMRPRefList = Trim(Request("hdMRPRef_Save"))

            If Trim(strMRPRefList) = "" Then Return False
            arrTemp = Split(strMRPRefList, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                If Trim(arrVal(0)) = "" Then Continue For
                dr = dtMRPRef_JWO.Select("MRPCostSheetID = '" & Trim(arrVal(0)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtMRPRef_JWO.NewRow()
                    Ndr("SeqNo") = i + 1
                    Ndr("MRPCostSheetID") = Trim(arrVal(0))
                    Ndr("AddOnInfo") = Trim(arrVal(3))

                    Ndr("Rate") = Val(arrVal(6))
                    Ndr("NumVal1_Capacity") = Val(arrVal(7))
                    Ndr("ComponentFormula") = Val(arrVal(8))
                    Ndr("Consumption") = Val(arrVal(9))
                    Ndr("ComponentValue") = Val(arrVal(10))

                    Ndr("JWO_MRPRate") = Val(arrVal(11))
                    Ndr("JWO_MRPCapacity") = Val(arrVal(12))

                    Ndr("Input") = Trim(arrVal(13))
                    Ndr("Output") = Trim(arrVal(14))
                    Ndr("IsSelected") = Val(arrVal(15))
                    Ndr("recDirty") = 1
                    dtMRPRef_JWO.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = i + 1
                    dr(0).Item("MRPCostSheetID") = Trim(arrVal(0))
                    dr(0).Item("AddOnInfo") = Trim(arrVal(3))

                    dr(0).Item("Rate") = Val(arrVal(6))
                    dr(0).Item("NumVal1_Capacity") = Val(arrVal(7))
                    dr(0).Item("ComponentFormula") = Val(arrVal(8))
                    dr(0).Item("Consumption") = Val(arrVal(9))
                    dr(0).Item("ComponentValue") = Val(arrVal(10))

                    dr(0).Item("JWO_MRPRate") = Val(arrVal(11))
                    dr(0).Item("JWO_MRPCapacity") = Val(arrVal(12))

                    dr(0).Item("Input") = Trim(arrVal(13))
                    dr(0).Item("Output") = Trim(arrVal(14))
                    dr(0).Item("IsSelected") = Val(arrVal(15))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next

            Return blnDirty
        End Function

        Private Function Save_MRPRef_31_36(ByVal strpRowHdr_ID As String) As Boolean
            Dim i As Integer
            Dim strQry, strInput, strOutput, strMRP_prowID As String

            For i = 0 To dtMRPRef_JWO.Rows.Count - 1
                If dtMRPRef_JWO.Rows(i).Item("recDirty") < 1 Then Continue For
                strQry = "Select MRPCostSheetID From VPOMRPRef " & _
                    " Where Isnull(VPOHdrID,'') = '" & strpRowHdr_ID & "' " & _
                    "       And MRPCostSheetID = '" & Trim(dtMRPRef_JWO.Rows(i).Item("MRPCostSheetID")) & "' "
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If dtMRPRef_JWO.Rows(i).Item("IsSelected") < 1 Then Continue For

                    strMRP_prowID = CommonFxn.GenerateNewID("VPOMRPRef")
                    strQry = "Insert into VPOMRPRef (pRowID, LocID, VPOHdrID, SeqNo, " & _
                        " MRPCostSheetID, AddOnInfo,Rate,NumVal1_Capacity,ComponentFormula,Consumption,ComponentValue,JWO_MRPRate,JWO_MRPCapacity,ComponentType, recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                        " Values( '" & strMRP_prowID & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowHdr_ID & "'," & _
                        " " & dtMRPRef_JWO.Rows(i).Item("SeqNo") & ", " & _
                        " '" & dtMRPRef_JWO.Rows(i).Item("MRPCostSheetID") & "', " & _
                        " '" & dtMRPRef_JWO.Rows(i).Item("AddOnInfo") & "', " & _
                        " " & Val(dtMRPRef_JWO.Rows(i).Item("Rate")) & ", " & _
                        " " & Val(dtMRPRef_JWO.Rows(i).Item("NumVal1_Capacity")) & ", " & _
                        " " & Val(dtMRPRef_JWO.Rows(i).Item("ComponentFormula")) & ", " & _
                        " " & Val(dtMRPRef_JWO.Rows(i).Item("Consumption")) & ", " & _
                        " " & Val(dtMRPRef_JWO.Rows(i).Item("ComponentValue")) & ", " & _
                        " " & Val(dtMRPRef_JWO.Rows(i).Item("JWO_MRPRate")) & ", " & _
                        " " & Val(dtMRPRef_JWO.Rows(i).Item("JWO_MRPCapacity")) & ", " & _
                        " 2,1, 1, getDate()," & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"

                    strInput = Trim(dtMRPRef_JWO.Rows(i).Item("Input"))
                    strOutput = Trim(dtMRPRef_JWO.Rows(i).Item("Output"))

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert MRP Ref!")
                        Return False
                    End If

                    'Input Output Material Data Insert
                    If Not Save_MRPRef_Input(strpRowHdr_ID, strMRP_prowID, strInput, 0) Then
                        ErrorCode2Msg("Could not insert MRP Ref!")
                        Return False
                    End If

                    If Not Save_MRPRef_Output(strpRowHdr_ID, strMRP_prowID, strOutput, 0) Then
                        ErrorCode2Msg("Could not insert MRP Ref!")
                        Return False
                    End If
                    'Input Output Material Data Insert

                Else
                    If dtMRPRef_JWO.Rows(i).Item("IsSelected") = 1 Then

                        strMRP_prowID = Trim(dtMRPRef_JWO.Rows(i).Item("pRowID"))
                        strQry = "Update VPOMRPRef Set " & _
                            " SeqNo = " & dtMRPRef_JWO.Rows(i).Item("SeqNo") & ", " & _
                            " AddOnInfo = '" & dtMRPRef_JWO.Rows(i).Item("AddOnInfo") & "', " & _
                            " Rate = " & Val(dtMRPRef_JWO.Rows(i).Item("Rate")) & ", " & _
                            " NumVal1_Capacity = " & Val(dtMRPRef_JWO.Rows(i).Item("NumVal1_Capacity")) & ", " & _
                            " ComponentFormula = " & Val(dtMRPRef_JWO.Rows(i).Item("ComponentFormula")) & ", " & _
                            " Consumption = " & Val(dtMRPRef_JWO.Rows(i).Item("Consumption")) & ", " & _
                            " ComponentValue = " & Val(dtMRPRef_JWO.Rows(i).Item("ComponentValue")) & ", " & _
                            " JWO_MRPRate = " & Val(dtMRPRef_JWO.Rows(i).Item("JWO_MRPRate")) & ", " & _
                            " JWO_MRPCapacity = " & Val(dtMRPRef_JWO.Rows(i).Item("JWO_MRPCapacity")) & ", " & _
                            " recEnable=1, recDirty=1,ComponentType=2, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOHdrID,'') = '" & strpRowHdr_ID & "'" & _
                            " And MRPCostSheetID ='" & Trim(dtMRPRef_JWO.Rows(i).Item("MRPCostSheetID")) & "' "

                        strInput = Trim(dtMRPRef_JWO.Rows(i).Item("Input"))
                        strOutput = Trim(dtMRPRef_JWO.Rows(i).Item("Output"))

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update MRP Ref!")
                            Return False
                        End If

                        'Input Output Material Data Insert
                        If Not Save_MRPRef_Input(strpRowHdr_ID, strMRP_prowID, strInput, 0) Then
                            ErrorCode2Msg("Could not insert MRP Ref!")
                            Return False
                        End If

                        If Not Save_MRPRef_Output(strpRowHdr_ID, strMRP_prowID, strOutput, 0) Then
                            ErrorCode2Msg("Could not insert MRP Ref!")
                            Return False
                        End If
                        'Input Output Material Data Insert

                    Else

                        strMRP_prowID = Trim(dtMRPRef_JWO.Rows(i).Item("pRowID"))



                        strInput = Trim(dtMRPRef_JWO.Rows(i).Item("Input"))
                        strOutput = Trim(dtMRPRef_JWO.Rows(i).Item("Output"))




                        'Input Output Material Data Insert
                        If Not Save_MRPRef_Input(strpRowHdr_ID, strMRP_prowID, strInput, 1) Then
                            ErrorCode2Msg("Could not insert MRP Ref!")
                            Return False
                        End If

                        If Not Save_MRPRef_Output(strpRowHdr_ID, strMRP_prowID, strOutput, 1) Then
                            ErrorCode2Msg("Could not insert MRP Ref!")
                            Return False
                        End If
                        'Input Output Material Data Insert


                        strQry = "Delete VPOMRPRef " & _
                            " Where Isnull(VPOHdrID,'') = '" & strpRowHdr_ID & "'" & _
                            " And MRPCostSheetID ='" & Trim(dtMRPRef_JWO.Rows(i).Item("MRPCostSheetID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete MRP Ref!")
                            Return False
                        End If

                    End If
                End If
            Next
            Return True
        End Function

        Private Function Save_MRPRef_Input(ByVal strVPOHDRID As String, ByVal strMRPRefpRowID As String, ByVal strInputDetail As String, ByVal WorkType As Integer) As Boolean
            Dim strMRPInput_prowID, sColorID, sSizeID, sWidth As String
            Dim IsColor, IsSize, iMatType As Integer

            Dim arrVal_I(), arrVal_II() As String

            'First Split
            arrVal_I = Split(strInputDetail, ")(")
            'First Split

            For i = 0 To arrVal_I.Length - 1

                If arrVal_I(i) <> "" Then

                    arrVal_II = Split(arrVal_I(i), "~")

                    IsColor = 0 : IsSize = 0 : sColorID = "" : sSizeID = "" : iMatType = 0 : sWidth = ""


                    If arrVal_II.Length < 14 Then Continue For

                    iMatType = Val(arrVal_II(6))
                    IsColor = Val(arrVal_II(9))
                    IsSize = Val(arrVal_II(10))

                    If iMatType = 0 Then
                        If IsSize > 0 Then sWidth = Val(arrVal_II(13))
                    Else
                        If IsSize > 0 Then sSizeID = Trim(arrVal_II(12))
                    End If
                    If IsColor > 0 Then sColorID = Trim(arrVal_II(11))




                    strQry = "Select pRowID From VPOInputMaterialDtl " & _
                   " Where Isnull(VPOMRPRefID,'') = '" & strMRPRefpRowID & "' " & _
                   "       And MRPInputMaterialID = '" & Trim(arrVal_II(0)) & "' And recEnable=1 "
                    DataSet = CommonFxn.GetData(strQry)

                    If WorkType = 0 Then


                        If DataSet.Tables(0).Rows.Count < 1 Then

                            strMRPInput_prowID = CommonFxn.GenerateNewID("VPOInputMaterialDtl")

                            strQry = "Insert into VPOInputMaterialDtl (pRowID, LocID, VPOMRPRefID, MRPInputMaterialID,MaterialID,Qty,numVal1 " & _
                            " ,ColorID,SizeID,MatWidth,recDirty, recEnable, recAddDt, recUser, recAddUser,recDt,AddOnInfo,VPOHdrID,IssueFrom) " & _
                            " Values( '" & strMRPInput_prowID & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                            " '" & strMRPRefpRowID & "'," & _
                            " '" & Trim(arrVal_II(0)) & "', " & _
                            " '" & Trim(arrVal_II(1)) & "', " & _
                            " '" & Val(arrVal_II(3)) & "', " & _
                            " " & Val(arrVal_II(6)) & ",'" & sColorID & "','" & sSizeID & "'," & Val(sWidth) & ",1, 1, getDate()," & _
                            " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate(),'','" & strVPOHDRID & "','" & Trim(arrVal_II(7)) & "')"


                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not insert MRP Input Material Ref!")
                                Return False
                            End If

                        Else

                            strQry = "Update VPOInputMaterialDtl Set " & _
                               " Qty = " & Val(arrVal_II(3)) & ", " & _
                               " IssueFrom = '" & Trim(arrVal_II(7)) & "', " & _
                               " ColorID = '" & sColorID & "', " & _
                               " SizeID = '" & sSizeID & "', " & _
                               " MatWidth = " & Val(sWidth) & ", " & _
                               " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                               " Where Isnull(VPOMRPRefID,'') = '" & strMRPRefpRowID & "'" & _
                               " And MRPInputMaterialID ='" & Trim(arrVal_II(0)) & "' "

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not update MRP Input Material Ref!")
                                Return False
                            End If

                        End If



                    Else

                        'Delete Input Material Record
                        If DataSet.Tables(0).Rows.Count > 0 Then
                            strQry = "Delete VPOInputMaterialDtl " & _
                             " Where Isnull(VPOMRPRefID,'') = '" & strMRPRefpRowID & "'" & _
                             " And MRPInputMaterialID ='" & Trim(arrVal_II(0)) & "' "

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not delete MRP Ref Input Material!")
                                Return False
                            End If

                        End If
                        'Delete Input Material Record


                    End If

                    'Null Condition End
                End If

            Next 'For Loop End



            'Delete MRP Input Ref


            Return True
        End Function

        Private Function Save_MRPRef_Output(ByVal strVPOHDRID As String, ByVal strMRPRefpRowID As String, ByVal strOutputDetail As String, ByVal WorkType As Integer) As Boolean

            Dim strMRPOutput_prowID, sColorID, sSizeID As String
            Dim arrVal_I(), arrVal_II() As String
            Dim IsColor, IsSize As Integer



            'First Split
            arrVal_I = Split(strOutputDetail, ")(")
            'First Split

            For i = 0 To arrVal_I.Length - 1

                If arrVal_I(i) <> "" Then



                    arrVal_II = Split(arrVal_I(i), "~")
                    IsColor = 0 : IsSize = 0 : sColorID = "" : sSizeID = ""

                    If arrVal_II.Length < 16 Then Continue For


                    IsColor = Val(arrVal_II(9))
                    IsSize = Val(arrVal_II(10))
                    If IsColor > 0 Then sColorID = Trim(arrVal_II(11))
                    If IsSize > 0 Then sSizeID = Trim(arrVal_II(12))




                    strQry = "Select pRowID From VPOOutputMaterialDtl " & _
                    " Where Isnull(VPOMRPRefID,'') = '" & strMRPRefpRowID & "' " & _
                    "       And MRPOutputMaterialID = '" & Trim(arrVal_II(0)) & "' And recEnable=1 "
                    DataSet = CommonFxn.GetData(strQry)

                    If WorkType = 0 Then




                        If DataSet.Tables(0).Rows.Count < 1 Then
                            strMRPOutput_prowID = CommonFxn.GenerateNewID("VPOOutputMaterialDtl")

                            strQry = "Insert into VPOOutputMaterialDtl (pRowID, LocID, VPOMRPRefID, MRPOutputMaterialID,MaterialID,Qty,AddOnInfo,DelvFrom,numVal1 " & _
                            " ,ColorID,SizeID,recDirty, recEnable, recAddDt, recUser, recAddUser,recDt,VPOHdrID,IsGSMApplicable,GSM) " & _
                            " Values( '" & strMRPOutput_prowID & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                            " '" & strMRPRefpRowID & "'," & _
                            " '" & Trim(arrVal_II(0)) & "', " & _
                            " '" & Trim(arrVal_II(1)) & "', " & _
                            " " & Val(arrVal_II(3)) & ", " & _
                            " '" & Trim(arrVal_II(6)) & "', " & _
                            " " & IIf(Trim(arrVal_II(7)) <> "", "'" & Trim(arrVal_II(7)) & "'", IIf(Trim(dtHdr.Rows(0).Item("DelvPlace")) = "", " '' ", "'" & dtHdr.Rows(0).Item("DelvPlace") & "'")) & "," & _
                            " 0,'" & sColorID & "','" & sSizeID & "',1, 1, getDate()," & _
                            " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate(),'" & strVPOHDRID & "'," & Val(arrVal_II(15)) & "," & Val(arrVal_II(16)) & ")"

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not insert MRP Output Material Ref!")
                                Return False
                            End If
                        Else

                            strQry = "Update VPOOutputMaterialDtl Set " & _
                               " Qty = " & Val(arrVal_II(3)) & ", " & _
                               " IsGSMApplicable = " & Val(arrVal_II(15)) & ", " & _
                              " ColorID = '" & sColorID & "', " & _
                               " GSM = " & Val(arrVal_II(16)) & ", " & _
                               " DelvFrom = " & IIf(Trim(arrVal_II(7)) <> "", "'" & Trim(arrVal_II(7)) & "'", IIf(Trim(dtHdr.Rows(0).Item("DelvPlace")) = "", " '' ", "'" & dtHdr.Rows(0).Item("DelvPlace") & "'")) & ", " & _
                               " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                               " Where Isnull(VPOMRPRefID,'') = '" & strMRPRefpRowID & "'" & _
                               " And MRPOutputMaterialID ='" & Trim(arrVal_II(0)) & "' "

                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not update MRP Output Material Ref!")
                                Return False
                            End If

                        End If

                    Else

                        'Delete Record Start
                        If DataSet.Tables(0).Rows.Count > 0 Then
                            strQry = "Delete From VPOOutputMaterialDtl " & _
                            " Where Isnull(VPOMRPRefID,'') = '" & strMRPRefpRowID & "' " & _
                           " And MRPOutputMaterialID = '" & Trim(arrVal_II(0)) & "' And recEnable=1 "
                            DataSet = CommonFxn.GetData(strQry)
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not Delete MRP Output Material Ref!")
                                Return False
                            End If

                        End If
                        'Delete Record End


                    End If


                End If

            Next





            Return True
        End Function
#End Region

#Region " Update Status "
        Private Sub DeleteVPO_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            strQry = ""
            'VPO Calculation Start
            If strVPOTypeID <> "36" Then
                'strQry = " Update VPOTaxCalculation Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '   " Where VPOHdr_ID='" & strpRowIDHdr & "' "

                strQry = " Delete From VPOTaxCalculation Where VPOHdr_ID='" & strpRowIDHdr & "' "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                    Exit Sub
                End If


                'strQry = " Update VPOTermsAndConditions Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '   " Where VPOHdr_ID='" & strpRowIDHdr & "' "

                strQry = " Delete From VPOTermsAndConditions Where VPOHdr_ID='" & strpRowIDHdr & "' "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                    Exit Sub
                End If


            End If
            'VPO Calculation End

            'VPO Detail Process Start
            If strVPOTypeID = "11" Then
                'strQry = " Update VPOItemProcess Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '   " Where VPOITemDtlID In (Select pRowID from  VPOITemDtl Where VPOHdrID='" & strpRowIDHdr & "' ) "



                strQry = " Delete From VPOItemProcess Where VPORawMatID In(Select pRowID from VPORawMaterial  Where VPOITemDtlID In (Select pRowID from VPOITemDtl Where VPOHdrID='" & strpRowIDHdr & "' )) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                    Exit Sub
                End If

                strQry = " Delete From VPORawMaterial Where VPOITemDtlID In (Select pRowID from VPOITemDtl Where VPOHdrID='" & strpRowIDHdr & "' ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                    Exit Sub
                End If

            End If
            'VPO Detail Process End

            'VPO Input Output Material Start
            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                strQry = " Delete From VPOInputMaterialDtl   Where VPOMRPRefID In ( Select pRowID from VPOMRPRef Where VPOHdrID='" & strpRowIDHdr & "' And ComponentType=2 ) "
                'strQry = " Update VPOInputMaterialDtl Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '   " Where VPOMRPRefID In ( Select pRowID from VPOMRPRef Where VPOHdrID='" & strpRowIDHdr & "' And ComponentType=2 )"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                    Exit Sub
                End If


                'strQry = " Update VPOOutputMaterialDtl Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '   " Where VPOMRPRefID In ( Select pRowID from VPOMRPRef Where VPOHdrID='" & strpRowIDHdr & "' And ComponentType=2 )"

                strQry = " Delete From VPOOutputMaterialDtl   Where VPOMRPRefID In ( Select pRowID from VPOMRPRef Where VPOHdrID='" & strpRowIDHdr & "' And ComponentType=2 ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                    Exit Sub
                End If
            End If
            'VPO Input Output Material End


            'MRP Ref Start
            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                'strQry = " Update VPOMRPRef Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '   " Where VPOHdrID = '" & strpRowIDHdr & "' And ComponentType=2 "
                strQry = " Delete From VPOMRPRef  Where VPOHdrID = '" & strpRowIDHdr & "' And ComponentType=2 "
            Else
                'strQry = " Update VPOMRPRef Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '          " Where ComponentType=1 And  VPOItemDtlID in ( Select pRowID from VPOITemDtl Where VPOHdrID='" & strpRowIDHdr & "') "
                strQry = " Delete From VPOMRPRef Where VPOItemDtlID in ( Select pRowID from VPOITemDtl Where VPOHdrID='" & strpRowIDHdr & "') "
            End If
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                Exit Sub
            End If
            'MRP Ref End




            'VPO Detail Part Start
            If ("_01_11_").IndexOf(strVPOTypeID) > 0 Then
                'strQry = " Update VPOITemDtl Set recEnable = 0, "
                'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                '   " Where VPOHdrID = '" & strpRowIDHdr & "' "
                strQry = " Delete From VPOITemDtl  Where VPOHdrID = '" & strpRowIDHdr & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                    Exit Sub
                End If
            End If
            'VPO Detail Part Start



            'VPO Header Start
            'strQry = " Update VPOHdr Set recEnable = 0, "
            'strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
            '   " Where pRowID = '" & strpRowIDHdr & "' "
            strQry = " Delete From VPOHdr Where pRowID = '" & strpRowIDHdr & "' "
            'Added tracking into DataAudit by Vivek Singh 23-jan-2016
            If CommonFxn.ExecuteQuery(strQry, strpRowIDHdr & "|" & strVPOTypeID, "Delete ", "VPOHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Cannot Delete " & strVPOTypeDescr & "!")
                Exit Sub
            End If
            'VPO Header End


            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorCode2Msg("")


            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--BTNDELETE--", UCase(sender.id)) > 0, 1, 0)
            If intCloseMe = 0 Then LoadDataTables(strpRowIDHdr)
            blnRefresh = True
        End Sub

        Private Sub SaveStatus_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick, btnCancelSet.ServerClick, btnHold.ServerClick, btnRework.ServerClick, btnApprove.ServerClick, btnReady.ServerClick
            Dim strErrMsg, strVPOStatus As String
            Select Case UCase(sender.id)
                Case "BTNCANCELSET"
                    strVPOStatus = "00"
                Case "BTNCLOSE"
                    strVPOStatus = "65"
                Case "BTNHOLD"
                    strVPOStatus = "18"
                Case "BTNAPPROVE"
                    strVPOStatus = "70"
                Case "BTNREADY"
                    strVPOStatus = "20"
                Case "BTNREWORK"
                    strVPOStatus = "00"
                Case "BTNDELETE"
                    strVPOStatus = "90"
                Case Else
                    strVPOStatus = "00"
            End Select

            strErrMsg = UpdateVPOStatus(strpRowIDHdr, strVPOStatus, Trim(Request("hdCancelReason")))
            If Trim(strErrMsg) <> "" Then
                ErrorCode2Msg(strErrMsg)
                Exit Sub
            End If

            intCloseMe = IIf(InStr("--BTNCANCEL--BTNCLOSE--BTNDELETE--", UCase(sender.id)) > 0, 1, 0)

            If intCloseMe = 0 Then LoadDataTables(strpRowIDHdr)

            blnRefresh = True
        End Sub
        'Update VPO Status By Deepak 7 Oct,2014
        Public Function UpdateVPOStatus(ByVal strVPOID As String, ByVal strStatus As String, ByVal strCancelReason As String) As String
            Dim arrCancelReason() As String
            Dim IsVPOApprovalBasedOrNot As Integer = 0
            '1-Means PO Not Approval,2-Means PO Approval Based

            If (Val(strStatus) = 70 And IsVPOApprovalEnabled) Or (Val(strStatus) = 20 And IsVPOApprovalEnabled = False) Then
                IsVPOApprovalBasedOrNot = IIf(IsVPOApprovalEnabled, 2, 1)
            End If


            strQry = " Update VPOHdr Set Status = '" & strStatus & "',ApprovalStatus=" & IsVPOApprovalBasedOrNot & ", "

            'If PO Cancel Then Excute
            If Val(strStatus) = 50 Then
                arrCancelReason = strCancelReason.Split("|")
                strQry &= " CancelID = " & IIf(Trim(arrCancelReason(0)) = "", "null", "'" & Trim(arrCancelReason(0)) & "'") & ", " & _
                    " CancelReason = '" & Replace(Trim(arrCancelReason(1)), "'", "''") & "', "
            End If
            'If PO Cancel Then Excute

            strQry &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strVPOID & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return "Cannot Update Status!"
            End If


            'Insert Log
            If Val(strStatus) = 20 Or Val(strStatus) = 50 Or Val(strStatus) = 65 Then
                POFxn.InsertModLog(IIf(Val(strStatus) = 50, "027", IIf(Val(strStatus) = 20, "029", "028")), strVPOID, "VPOHdr", "VPO Status changed to " & IIf(Val(strStatus) = 50, "Cancelled", IIf(Val(strStatus) = 20, "On Hold", "Closed")))
            End If
            'Insert Log

            Return ""
        End Function
        'Update VPO Status By Deepak 7 Oct,2014

#End Region

#Region " Send Mail "
        Sub DisplayIntimationDtl()
            If Not blnShowSendMailDialog Then Exit Sub

            Dim sValue As String
            Dim bIntimation As Boolean = True
            Dim ds As DataSet

            sValue = " Select Top 1 recDt As IntimationDt From VPOMRPRateIntimationDetail where VPOHdrID = '" & strpRowIDHdr & "' Order By recDt desc"
            ds = CommonFxn.GetData(sValue)
            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then
                bIntimation = False
            End If

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' -- Heading -------------------------------------------------------
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap align='left' colspan='5' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<input type='hidden' id='hdVPOpRowID' name='hdVPOpRowID' value='" & strpRowIDHdr & "'>")
            Response.Write("<input type='hidden' id='hdVPOTypeID' name='hdVPOTypeID' value='" & strVPOTypeID & "'>")
            Response.Write("<input type='hidden' id='hdVenderName' name='hdVenderName' value='" & strVenderName & "'>")
            Response.Write("<input type='hidden' id='hdVendorAbbr' name='hdVendorAbbr' value='" & strVendorAbbr & "'>")
            Response.Write("<a id='QRComments' class='questext2 Bold SmallCaps' href='#Top'>&nbsp;MRP Rate & Quantity Intimation</a>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver'>&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Intimation ----------------------------------------------------
            If bIntimation Then
                sValue = Format(ds.Tables(0).Rows(0).Item("IntimationDt"), "dd-MMM-yyyy h:mm tt")
            Else : sValue = "Pending"
            End If
            Response.Write("<tr height='24px'>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver questext2 Bold'>&nbsp;Intimation&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderRight BorderTopSilver questext2'>&nbsp;&nbsp;&nbsp;&nbsp;Sent On&nbsp;</td>")
            Response.Write("<td nowrap width='28%' align='left' valign='middle' class='BorderRight BorderTopSilver " & IIf(bIntimation, "questext2", "ErrorMessage") & " Bold'>")
            Response.Write("&nbsp;" & sValue & "&nbsp;</td>")

            Response.Write("<td nowrap colspan='2' width='69%' align='left' valign='middle' class='BorderTopSilver questext2'>&nbsp;&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")

            Response.Write("<input type='button' name='blnVerificationIntimation' id='blnVerificationIntimation' " _
                           & " value='" & IIf(bIntimation, "Re-", "") & "Send Intimation ... ' onclick='javascript:ShowMRPRateEmailBox()' " _
                           & " class='InputButtonBorder XXSmall' style='width: 160px; height: 20px; margin: 2px;' />")

            Response.Write("&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            ' -- Bottom Gap ----------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='6' valign='top' class='BorderTopSilver NinePX'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------

            Response.Write("</table>")
        End Sub

        Function LoadDefaultEmailList(ByVal VPOHdrID As String) As DataTable
            Dim sQry As String
            Dim ds As DataSet
            sQry = "Select distinct Name, EmailID From VPOMrpRateIntimationDetail Where VPOHdrID = '" & VPOHdrID & "'"
            ds = CommonFxn.GetData(sQry)
            If ds Is Nothing OrElse ds.Tables.Count < 1 Then Return Nothing
            Return ds.Tables(0)
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Function MRPRateIntimation_SendScript(ByVal VPOHdrID As String) As String
            Dim iLoop As Integer
            Dim strSomeScript As String
            strSomeScript = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strSomeScript &= "Intimation_Email_setVars(" & CommonFxn.User.ScreenType & "); " & vbNewLine

            '' ---------- Add Email IDs --------------------------------------------------------------------
            dt_Email = LoadDefaultEmailList(VPOHdrID)
            If Not IsNothing(dt_Email) AndAlso dt_Email.Rows.Count > 0 Then
                For iLoop = 0 To dt_Email.Rows.Count - 1
                    If Trim(dt_Email.Rows(iLoop).Item("EmailID")) = "" Then Continue For
                    strSomeScript &= "Intimation_Email_addItem(" & _
                        "'', '" & Replace(Trim(dt_Email.Rows(iLoop).Item("Name")), "'", "&#39;") & "', " & _
                        " '" & Replace(Trim(dt_Email.Rows(iLoop).Item("EmailID")), "'", "&#39;") & "',1);" & vbNewLine
                Next
            Else
                strSomeScript &= "Intimation_Email_AddNewRow(0);" & vbNewLine
            End If
            strSomeScript &= "Intimation_Email_SetIndex(Intimation_Email_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Function SendMRPRateIntimation_ViaMail(ByVal VendorAbbr As String, ByVal VendorCaption As String, ByVal VPOTypeID As String, ByVal VPOHdrID As String, ByVal EmailList As String) As String
            Dim dtMailList, dtItemList As DataTable
            Dim dsItem As DataSet
            Dim drPr As DataRow()
            Dim sSubject, sMailBody, sEmailID, sQry, sNewID, sVal, sVal1 As String
            Dim IsMRPQty, IsMRPRate, IsRate, IsQty, IsFixRate As Integer
            Dim excessAmt As Double
            IsMRPRate = 0 : IsMRPQty = 0 : IsRate = 0 : IsQty = 0 : excessAmt = 0 : IsFixRate = 0
            dtMailList = GetIntimationDetails(EmailList)
            sVal1 = ""
            dsItem = GetHigherPriceList(VPOHdrID, VPOTypeID)
            dtItemList = dsItem.Tables(0)

            'For L = 0 To dtItemList.Rows.Count
            '    If Val(dtItemList.Rows(L).Item("OrderQty")) > Val(dtItemList.Rows(L).Item("ISMRPQTY")) Then IsMRPQty = 1
            '    If Val(dtItemList.Rows(L).Item("ItemPrice")) > Val(dtItemList.Rows(L).Item("IsMRPRate")) Then IsMRPRate = 1
            'Next


            sVal = "<table border='0' cellpadding='0' cellspacing='0' width='100%'> "
            If VPOTypeID = "11" Or VPOTypeID = "01" Then
                sVal &= " <tr style='background-color:#f9edbe;font-size:12px;height:24px;'>" & _
                    " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;border-left:1px solid #ccc;text-align:center;'>Sr No.</td>" & _
                    " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Materials</td>" & _
                    " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Order Qty</td>" & _
                    " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>MRP Qty</td>" & _
                    IIf(VPOTypeID = "11", " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Processes</td>", "") & _
                    " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Rate</td>" & _
                    " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>MRP or Master Rate</td>" & _
                    " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Type</td>"
                '" </tr>"
            Else
                sVal &= " <tr style='background-color:#f9edbe;font-size:12px;height:24px;'>" & _
                   " <td style='border-left:1px solid #ccc;border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Sr No.</td>" & _
                   " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>MRP No</td>" & _
                   " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Production Activity</td>" & _
                   " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Price</td>" & _
                   " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>MRP</td>"
                '" </tr>"
            End If

            sVal &= " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Difference</td>" & _
                " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Total Value</td>" & _
                " <td style='border-top:1px solid #ccc;border-bottom:1px solid #ccc;border-right:1px solid #ccc;text-align:center;'>Total Excess Amount</td>" & _
                " </tr>"

            If VPOTypeID = "11" Then
                dtItemList = dsItem.Tables(1)
            End If

            For b = 0 To dtItemList.Rows.Count - 1
                IsRate = 0 : IsQty = 0 : IsFixRate = 0
                Dim ISDivRem As Integer = 0
                If VPOTypeID = "01" Or VPOTypeID = "11" Then
                    If Val(dtItemList.Rows(b).Item("IsMRPRef")) > 0 Then
                        If Val(dtItemList.Rows(b).Item("VPORate")) > Val(dtItemList.Rows(b).Item("MRPRate")) Then IsMRPRate = 1 : IsRate = 1
                        If Val(dtItemList.Rows(b).Item("VPOQty")) > Val(dtItemList.Rows(b).Item("MRPQty")) Then IsMRPQty = 1 : IsQty = 1
                    Else
                        If VPOTypeID = "01" Then If Val(dtItemList.Rows(b).Item("VPORate")) > Val(dtItemList.Rows(b).Item("FixMatRate")) Then IsRate = 1 : IsFixRate = 1
                        If VPOTypeID = "11" Then If Val(dtItemList.Rows(b).Item("VPORate")) > Val(dtItemList.Rows(b).Item("PRMasterRate")) Then IsRate = 1 : IsFixRate = 1
                    End If



                    sVal &= "<tr style='font-size:12px;height:24px;'>"
                    sVal &= "<td align='center' style='border:1px solid #ccc; border-top:none;'>" & b + 1 & "</td>"
                    sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & dtItemList.Rows(b).Item("ItemDescr") & "</td>"
                    sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsQty > 0, Val(dtItemList.Rows(b).Item("VPOQty")), "") & "</td>"
                    sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsQty > 0, Val(dtItemList.Rows(b).Item("MRPQty")), "") & "</td>"

                    If VPOTypeID = "11" Then
                        sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & dtItemList.Rows(b).Item("ProcessDescr") & "</td>"
                    End If

                    sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsRate > 0, Val(dtItemList.Rows(b).Item("VPORate")), "") & "</td>"

                    If Val(dtItemList.Rows(b).Item("IsMRPRef")) > 0 Then
                        sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsRate > 0, Val(dtItemList.Rows(b).Item("MRPRate")), "") & "</td>"
                    Else
                        If VPOTypeID = "01" Then
                            sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsRate > 0, Val(dtItemList.Rows(b).Item("FixMatRate")), "") & "</td>"
                        Else
                            sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsRate > 0, Val(dtItemList.Rows(b).Item("PRMasterRate")), "") & "</td>"
                        End If
                    End If

                    sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsRate > 0 And IsQty > 0, "" & IIf(Val(dtItemList.Rows(b).Item("IsMRPRef")) > 0, "Rate", "Master Rate") & " & Qty", IIf(IsRate > 0, "" & IIf(Val(dtItemList.Rows(b).Item("IsMRPRef")) > 0, "Rate", "Master Rate") & "", "Qty")) & "</td>"
                    'sVal &= "</tr>"
                Else
                    If Val(dtItemList.Rows(b).Item("VPORate")) > Val(dtItemList.Rows(b).Item("MRPRate")) Then IsRate = 1
                    sVal &= "<tr style='font-size:12px;height:24px;'>"
                    sVal &= "<td align='center' style='border:1px solid #ccc; border-top:none;'>" & b + 1 & "</td>"
                    sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & dtItemList.Rows(b).Item("POMRPHdrID") & "</td>"
                    sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & dtItemList.Rows(b).Item("PActivityDS") & "</td>"
                    sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & Val(dtItemList.Rows(b).Item("VPORate")) & "</td>"
                    sVal &= "<td style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & Val(dtItemList.Rows(b).Item("MRPRate")) & "</td>"
                    'sVal &= "</tr>"


                End If

                'If VPOTypeID <> "11" Then
                If Val(dtItemList.Rows(b).Item("IsMRPRef")) > 0 Then
                    'excessAmt = Val(dtItemList.Rows(b).Item("TAmount") - (dtItemList.Rows(b).Item("MRPQty") * dtItemList.Rows(b).Item("MRPRate")))
                    sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & IIf(IsRate > 0, Val(dtItemList.Rows(b).Item("VPORate")) - Val(dtItemList.Rows(b).Item("MRPRate")), "") & IIf(IsQty > 0, IIf(IsRate > 0, ", ", "") & Val(dtItemList.Rows(b).Item("VPOQty")) - Val(dtItemList.Rows(b).Item("MRPQty")), "") & "</td>"
                Else
                    If VPOTypeID = "01" Then
                        sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & Val(dtItemList.Rows(b).Item("VPORate")) - Val(dtItemList.Rows(b).Item("FixMatRate")) & "</td>"
                        'excessAmt = Val(dtItemList.Rows(b).Item("TAmount")) - ((Val(dtItemList.Rows(b).Item("TAmount")) / Val(dtItemList.Rows(b).Item("VPORate"))) * Val(dtItemList.Rows(b).Item("FixMatRate")))
                    Else
                        sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & Val(dtItemList.Rows(b).Item("VPORate")) - Val(dtItemList.Rows(b).Item("PRMasterRate")) & "</td>"
                        'excessAmt = Val(dtItemList.Rows(b).Item("TAmount")) - ((Val(dtItemList.Rows(b).Item("TAmount")) / Val(dtItemList.Rows(b).Item("VPORate"))) * Val(dtItemList.Rows(b).Item("PRMasterRate")))
                    End If
                End If


                sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>" & Val(dtItemList.Rows(b).Item("TAmount")) & "</td>"
                sVal &= "<td align='right' style='border-right:1px solid #ccc; border-bottom:1px solid #ccc;'>"

                ' ----- Excess Amount ------------------------------------
                If Val(dtItemList.Rows(b).Item("IsMRPRef")) > 0 Then
                    sVal &= "" & Val(dtItemList.Rows(b).Item("TAmount") - (dtItemList.Rows(b).Item("MRPQty") * dtItemList.Rows(b).Item("MRPRate")))
                Else
                    If VPOTypeID = "01" Then
                        sVal &= Val(dtItemList.Rows(b).Item("TAmount")) - (Val(dtItemList.Rows(b).Item("VPOQty")) * Val(dtItemList.Rows(b).Item("FixMatRate")))
                    Else
                        sVal &= Val(dtItemList.Rows(b).Item("TAmount")) - (Val(dtItemList.Rows(b).Item("VPOQty")) * Val(dtItemList.Rows(b).Item("PRMasterRate")))
                    End If
                End If
                ' --------------------------------------------------------
                sVal &= "</td>"
                sVal &= "</tr>"
            Next
            sVal &= "</table>"

            sSubject = "{" & Trim(CommonFxn.SystemValues.Item("ProductName")) & "} RE: " & " " & _
           Trim(VendorAbbr) & " No. " & Trim(dsItem.Tables(0).Rows(0).Item("IIVPONo")) & " " & _
           "[" & Trim(VendorCaption) & " : " & dsItem.Tables(0).Rows(0).Item("Vendor") & "] is Ready."


            sSubject &= IIf(VPOTypeID = "01", IIf(IsMRPRate > 0 And IsMRPQty > 0 And IsFixRate > 0, "Material has higher price than MRP rate or Master Material rate and qty is also greater than MRP qty.", IIf(IsMRPRate > 0 And IsFixRate > 0, "Some Material has higher price than MRP rate or Master Material rate.", IIf(IsFixRate > 0 And IsMRPQty > 0, "Material has higher price than Master Material rate and qty is also greater than MRP qty.", IIf(IsMRPRate > 0 And IsMRPQty > 0, "Material has higher price than MRP rate and qty is also greater than MRP qty.", IIf(IsMRPQty > 0, "Some Material has higher qty than MRP qty.", IIf(IsMRPRate > 0, "Some Material has higher price than MRP rate.", "Some Material has higher price than Master Material rate.")))))), IIf(VPOTypeID = "11", IIf(IsMRPRate > 0 And IsMRPQty > 0 And IsFixRate > 0, "Some Processes has higher price than MRP rate or Master Rate and Material qty is also greater than MRP qty.", IIf(IsMRPRate > 0 And IsFixRate > 0, "Some Processes has higher price than MRP rate or Master Rate.", IIf(IsFixRate > 0 And IsMRPQty > 0, "Some Processes has higher price than Master Process Rate and Material qty is also greater than MRP qty.", IIf(IsMRPQty > 0 And IsMRPRate > 0, "Some Processes has higher price than MRP rate and Material qty is also greater than MRP qty.", IIf(IsFixRate > 0, "Some Processes has higher price than Master Process rate.", IIf(IsMRPRate > 0, "Some Processes has higher price than MRP Process rate.", "Some Material has higher qty than MRP qty.")))))), "Some Production Activity has higher price than MRP rate."))

            ' ----- Build Mail Body --------------------------------------------
            sMailBody = "Dear Sir/Madam <br/> <br/> Following " & IIf(VPOTypeID = "01", IIf(IsMRPRate > 0 And IsMRPQty > 0 And IsFixRate > 0, "Material has higher price than MRP rate or Master Material rate and qty is also greater than MRP qty.", IIf(IsMRPRate > 0 And IsFixRate > 0, "Some Material has higher price than MRP rate or Master Material rate.", IIf(IsFixRate > 0 And IsMRPQty > 0, "Material has higher price than Master Material rate and qty is also greater than MRP qty.", IIf(IsMRPRate > 0 And IsMRPQty > 0, "Material has higher price than MRP rate and qty is also greater than MRP qty.", IIf(IsMRPQty > 0, "Some Material has higher qty than MRP qty.", IIf(IsMRPRate > 0, "Some Material has higher price than MRP rate.", "Some Material has higher price than Master Material rate.")))))), IIf(VPOTypeID = "11", IIf(IsMRPRate > 0 And IsMRPQty > 0 And IsFixRate > 0, "Some Processes has higher price than MRP rate or Master Rate and Material qty is also greater than MRP qty.", IIf(IsMRPRate > 0 And IsFixRate > 0, "Some Processes has higher price than MRP rate or Master Rate.", IIf(IsFixRate > 0 And IsMRPQty > 0, "Some Processes has higher price than Master Process Rate and Material qty is also greater than MRP qty.", IIf(IsMRPQty > 0 And IsMRPRate > 0, "Some Processes has higher price than MRP rate and Material qty is also greater than MRP qty.", IIf(IsFixRate > 0, "Some Processes has higher price than Master Process rate.", IIf(IsMRPRate > 0, "Some Processes has higher price than MRP Process rate.", "Some Material has higher qty than MRP qty.")))))), "Production Activity has higher price than MRP rate."))

            sMailBody &= sVal

            ' ----- Send Mail's ------------------------------------------------
            Dim MailObj As New BuyerEaseBH.SendingMails(CommonFxn)

            For i = 0 To dtMailList.Rows.Count - 1
                If Val(dtMailList.Rows(i).Item("IsSelected")) < 1 Then Continue For
                sEmailID = dtMailList.Rows(i).Item("EmailID")
                If Not MailObj.SendMail("", CommonFxn.User.Name, sEmailID, sSubject, sMailBody, "", True, False) Then
                    FrontObject.EmailSendingLog(0, "VPOINT" & VPOTypeID, IIf(VPOTypeID = "01", "Supplier", IIf(VPOTypeID = "11", "Processor", IIf(VPOTypeID = "31", "Job Worker", "Internal Work"))) & " Mail Intimation", sEmailID, sSubject, "", "", "", "", VPOHdrID, "", 0, "", "")
                    Return "Mail could not send.!0"
                End If
                FrontObject.EmailSendingLog(1, "VPOINT" & VPOTypeID, IIf(VPOTypeID = "01", "Supplier", IIf(VPOTypeID = "11", "Processor", IIf(VPOTypeID = "31", "Job Worker", "Internal Work"))) & " Mail Intimation", sEmailID, sSubject, "", "", "", "", VPOHdrID, "", 0, "", "")
            Next

            ' ----- Update Mail Status -----------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                Return "Mail successfully sent but Mail send status could not save in database.!0"
            End If

            For j = 0 To dtMailList.Rows.Count - 1
                sNewID = CommonFxn.GenerateNewID("VPOMRPRateIntimationDetail")
                sQry = " Insert Into VPOMRPRateIntimationDetail " & _
                    " (pRowID, LocID, VPOHdrID, EmailID, Name, recUser, recAddUser) " & _
                    " Values (" & _
                    " '" & sNewID & "'," & _
                    " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                    " '" & Trim(VPOHdrID) & "'," & _
                    " '" & Trim(dtMailList.Rows(j).Item("EmailID")) & "'," & _
                    " '" & Trim(dtMailList.Rows(j).Item("Name")) & "'," & _
                    " '" & CommonFxn.User.ID & "'," & _
                    " '" & CommonFxn.User.ID & "'" & _
                    " ) "

                If CommonFxn.ExecuteQuery(sQry) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Return "Mail successfully sent but Mail send status could not save in database.!0"
                End If
            Next
            CommonFxn.ExecuteQuery("Commit Tran")

            Return "Mail successfully sent.!1"
        End Function

        Function GetHigherPriceList(ByVal VOPHdrID As String, ByVal VPOTypeID As String) As DataSet
            Dim strSql As String = ""
            Dim ds As DataSet
            If VPOTypeID = "11" Or VPOTypeID = "01" Then
                strSql = " Select * from ( " & _
                    "Select Dtl.pRowID, Dtl.VPOHdrID, Dtl.ItemID,IsNull(Mst.ItemNo,'') As ItemNo,IsNull(Mst.ItemDescr,'') As ItemDescr, Dtl.ItemPrice As VPORate,Isnull(Dtl.OrderQty,0) As VPOQty," & _
                    " Isnull(Ven.DisplayName,'') As Vendor,Hdr.VPOTypeID, ISNULL(Hdr.IIVPONo,'') As IIVPONo,Count(Ref.pRowID) As IsMRPRef, Dtl.TAmount, " & _
                    " Sum(Isnull(Ref.MaterialQty,0)) As MRPQty ,Isnull(Max(Ref.Rate),0) As MRPRate, " & _
                    " Isnull((Select dbo.GetMaterialRate(DTL.ItemID,Hdr.VPODate)),0) As FixMatRate " & _
                    " from VPOItemDtl DTL " & _
                    " Inner Join VPOHdr Hdr On Hdr.pRowID = Dtl.VPOHdrID  " & _
                    " Left Join VPOMRPRef Ref on Ref.VPOItemDtlID=DTL.pRowID " & _
                    " Left JOIN AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
                    " Left Join VwMaterialMst Mst on Mst.pRowID=Dtl.ItemID " & _
                    " Where Dtl.recEnable=1 And Dtl.VPOHdrID='" & VOPHdrID & "' "

                strSql &= " Group By Dtl.pRowID,Hdr.VPODate, Dtl.VPOHdrID, Dtl.ItemID,IsNull(Mst.ItemNo,''),IsNull(Mst.ItemDescr,''), Dtl.ItemPrice,Isnull(Dtl.OrderQty,0),Isnull(Ven.DisplayName,''),Hdr.VPOTypeID,ISNULL(Hdr.IIVPONo,''), Dtl.TAmount "

                If VPOTypeID = "11" Then
                    strSql &= " Having (Isnull(Dtl.OrderQty,0) > Sum(Isnull(Ref.MaterialQty,0)) Or Dtl.pRowID in (Select Dtl1.pRowID from VPOItemProcess PRO Inner Join VPORawMaterial RM on RM.pRowID=PRO.VPORawMatID " & _
                        " Inner Join VPOItemDTL DTL1 on DTL1.pRowID=RM.VPOItemDTLID Where DTL1.VPOHdrID='" & VOPHdrID & "' And DTL1.recEnable=1  And " & _
                        " PRO.recEnable=1 And IsNull(PRO.Rate,0)>IsNull(PRO.MRPRefRate,0)))"
                End If

                strSql &= "  ) As T "
                strSql &= IIf(VPOTypeID = "01", " Where Isnull(VPORate,0)>Isnull(FixMatRate,0) Or  (IsMRPRef>0 And ((VPORate>MRPRate) Or (Isnull(VPOQty,0)>Isnull(MRPQty,0))) ) ", "")

                If VPOTypeID = "11" Then
                    strSql &= "          " & Chr(253) & "            "
                    strSql &= "Select * From ( "
                    strSql &= " Select DTL.pRowID,Isnull(Mst.ItemDescr,'') As RMDescr,ISNULL(gmProc.MainDescr,'') As ProcessDescr,IsNull(PRO.MRPRefRate,0) As MRPRate, "
                    strSql &= " IsNull(PRO.Rate,0) As VPORate, RM.IssueQty As RMIssueQty, DTL.OrderQty As VPOQty, PRO.TotalValue As TAmount, "
                    strSql &= " IsNull(MMst.ItemDescr,'') As ItemDescr, Isnull(Ref.MaterialQty,0) As MRPQty,(Case When Isnull(Ref.pRowID,'')<>'' Then 1 Else 0 ENd) As IsMRPRef, "
                    strSql &= " Isnull((Select Isnull(MstPR.Rate,0) from MaterialMstProcessDetail MstPR Where MstPR.MaterialID=DTL.ItemID And MstPR.ProcessID=PRO.ProcessID And MstPR.recEnable=1 ),0) As PRMasterRate "
                    strSql &= " from VPOItemProcess PRO "
                    strSql &= " Inner Join VPORawMaterial RM on RM.pRowID=PRO.VPORawMatID "
                    strSql &= " Inner Join VPOItemDTL DTL on DTL.pRowID=RM.VPOItemDTLID "
                    strSql &= " Left Join VwMaterialMst Mst on Mst.pRowID=RM.RMaterialID "
                    strSql &= " Left Join VwMaterialMst MMst on MMst.pRowID=Dtl.ItemID "
                    strSql &= " Left Join VPOMRPRef Ref on Ref.VPOItemDtlID=DTL.pRowID "
                    strSql &= " Left Join GenMst gmProc On gmProc.pGenRowID = PRO.ProcessID And gmProc.GenID = '045' And gmProc.numVal3 = 8 "
                    strSql &= " Where DTL.VPOHdrID='" & VOPHdrID & "' And DTL.recEnable=1  And PRO.recEnable=1  "
                    strSql &= " ) ABC Where  (IsNull(ABC.VPORate,0)>IsNull(ABC.MRPRate,0) And ABC.IsMRPRef>0) Or  (IsNull(ABC.VPORate,0)>IsNull(ABC.PRMasterRate,0) And ABC.IsMRPRef<1) "
                    'following or condition added by mohit on 07 dec 2015 on Toram request
                    strSql &= " Or (ABC.VPOQty > ABC.MRPQty)"
                End If
            Else
                strSql &= "Select Ref.VPOHdrID,Hdr.VPOTypeID,Isnull(Hdr.PActivity,'') PActivityID,Isnull(Activity.MainDescr,'') As PActivityDS,CS.POMRPHdrID, "
                strSql &= "Isnull(Ref.Rate,0) As VPORate,Isnull(0,0) As VPOQty,Isnull(Ref.JWO_MRPRate,0)  As MRPRate, "
                strSql &= "ISNULL(Hdr.IIVPONo,'') As IIVPONo,Hdr.VPOTypeID,1 As IsMRPRef, Ref.ComponentValue As TAmount, "
                strSql &= IIf(VPOTypeID = "36", " Isnull(Ven.MainDescr,'') As Vendor ", " Isnull(Ven.DisplayName,'') As Vendor ")
                strSql &= "from VPOMRPRef Ref "
                strSql &= "Inner Join POMRPCostsheet CS on CS.pRowID=Ref.MRPCostsheetID "
                strSql &= "Inner Join VPOHdr Hdr On Hdr.pRowID = Ref.VPOHdrID  "
                strSql &= IIf(VPOTypeID = "36", " Left JOIN GenMst Ven On Ven.pGenRowID = Hdr.VendorID And Ven.GenID='445' And Ven.numVal3=1 ", " Left JOIN AssoHeader Ven On Ven.pRowID = Hdr.VendorID ")
                strSql &= " Left Join GenMst Activity On Activity.pGenRowID = Isnull(Hdr.PActivity,'') And Activity.numVal3=3 And Activity.GenID='045' "
                strSql &= " Where Isnull(Ref.Rate,0)>Isnull(Ref.JWO_MRPRate,0) And Hdr.VPOTypeID='" & VPOTypeID & "' And Ref.recEnable=1 And Ref.VPOHdrID='" & VOPHdrID & "' "
            End If

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            Try
                ds = CommonFxn.GetData(strSql)
            Catch ex As Exception
                Return Nothing
            End Try

            If ds Is Nothing OrElse ds.Tables.Count < 1 Then Return Nothing
            Return ds
        End Function

        Private Function GetIntimationDetails(ByVal emailList As String) As DataTable
            Dim ndrDetails As DataRow
            Dim arrRowDetail(), arrDetails() As String
            Dim intLoop As Integer
            Dim dt_Email As New DataTable

            ' ------- GET Email Details ---------------------------------------
            If Trim(emailList) = "" Then Return dt_Email
            arrRowDetail = Split(emailList, "|~!")
            If IsNothing(arrRowDetail) Then Return dt_Email

            dt_Email.Columns.Add("Name")
            dt_Email.Columns.Add("EmailID")
            dt_Email.Columns.Add("IsSelected")

            For intLoop = 0 To arrRowDetail.Length - 1
                arrDetails = Split(arrRowDetail(intLoop), "!~|")

                ndrDetails = dt_Email.NewRow()

                ndrDetails("Name") = Trim(arrDetails(0))
                ndrDetails("EmailID") = Trim(arrDetails(1))
                ndrDetails("IsSelected") = Val(arrDetails(2))

                dt_Email.Rows.Add(ndrDetails)

            Next
            Return dt_Email
            ' -----------------------------------------------------------------
        End Function

        Function IsSendMail() As Boolean
            ' Applicable only in SPO and Process Order, because Item Price is not editable in JWO and IWO
            If InStr("_01_11_31_", strVPOTypeID) < 0 Then Return False

            ' Show Email Send option, only if VPO is Ready
            If Val(dtHdr.Rows(0).Item("Status")) <> 20 Then Return False


            Dim dsItem As DataSet
            ' check is there any item or process that has higher price than MRP Rate
            dsItem = GetHigherPriceList(strpRowIDHdr, strVPOTypeID)
            If dsItem Is Nothing OrElse dsItem.Tables(0).Rows.Count < 1 Then Return False
            Return True
        End Function

#End Region

#Region "Calculation"
        Protected Function CalculateTotalAmount() As Decimal
            Dim sVPOItemDtl_RowID As String
            Dim dr_row() As DataRow
            Dim sItemQTY, Calculate, TotalAmount As Decimal

            If strVPOTypeID = "11" Then
                If dtVPODtl.Rows.Count < 1 Then Return 0
                If IsNothing(dtMaterialProcess) Then Return 0
                If dtMaterialProcess.Rows.Count < 1 Then Return 0

                Calculate = 0 : TotalAmount = 0

                For T = 0 To dtVPODtl.Rows.Count - 1
                    sVPOItemDtl_RowID = Trim(dtVPODtl.Rows(T)("pRowID"))
                    sItemQTY = Val(dtVPODtl.Rows(T)("OrderQTy"))
                    dr_row = dtMaterialProcess.Select("Isnull(VPOItemDtlID,'')='" & sVPOItemDtl_RowID & "'")
                    If (dr_row.Length) > 0 Then

                        For d = 0 To dr_row.Length - 1
                            Calculate = Val(dr_row(d)("Rate")) * sItemQTY
                            TotalAmount += Calculate
                        Next

                    End If
                Next
            ElseIf strVPOTypeID = "31" Then
                If IsNothing(dtMRPRef_JWO) Then Return 0
                For T = 0 To dtMRPRef_JWO.Rows.Count - 1
                    TotalAmount += Val(dtMRPRef_JWO.Rows(T)("ComponentValue"))
                Next
            End If

            Return TotalAmount
        End Function
#End Region

#Region "HTML Data"

        'MRP Ref Final Output Item in Job Work Order And Internal Work Order
        Protected Sub VPO_ItemOutputHdr()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "MRPItemDetail")
            Response.Write("<table name='exHdrMRPItemDetailTable' id='exHdrMRPItemDetailTable' " _
                   & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                   & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -- MRP Material Header --------------------------------------
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='1' nowrap class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & "MRPItemDetail" & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImgMRPItemDetail' id='exImgMRPItemDetail' />")
            Response.Write("&nbsp;<a id='MRPItemDetail' name='MRPItemDetail' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "MRPItemDetail" & Chr(34) & ", true)'>")
            Response.Write("Item Output</a>")
            Response.Write("</td>")
            Response.Write("<td id='exMRPItemDetail' name='exMRPItemDetail' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                           & " colspan='5' align='right' class='BorderTopSilver'>&nbsp;")
            If blnAddMRPRef Then
                Response.Write("<a href='javascript:OpenItemHelp(" & Chr(34) & "MRP_VPO" & Trim(strVPOTypeID) & "" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMRPRefstring" & Chr(34) & "," & Chr(34) & "hdMRPRefID" & Chr(34) & "," & Chr(34) & "btnMRPRef_AddRow" & Chr(34) & ")' class='AncHomePage XXSmall' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select MRP Ref") & " >Add MRP Ref</a>")
            End If

            Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")

            Response.Write("</td>")
            Response.Write("<td id='exMRPItemDetailNot' name='exMRPItemDetailNot' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                        & " colspan='5' align='right' class='BorderTopSilver'>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")

            'Production Activity Tr in 7 Column
            Response.Write("<tr id='exMRPItemDetail' name='exMRPItemDetail' height='22' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td nowrap width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a href='javascript:CallForm(" & Chr(34) & "PACTIVITY" & Chr(34) & ") ' id='A1' class='questions'>&nbsp;Production Activity&nbsp;</a>")
            Response.Write("</td>")
            Response.Write("<td colspan='2' width='40%' class='BorderTopSilver  BorderLeftSilver questext'>")

            Response.Write("<a class='InputNoBorder AncHomePage' style='width:100%;' id='Anchor_Activity' name='Anchor_Activity'>")
            Response.Write("<input id='hdActivity' name='hdActivity' type='text' value='" & strPActivityName & "' readonly class='InputNoBorder'  style='width:100%' />")
            Response.Write("</a >")

            Response.Write("<input type='hidden' value='" & strPActivityID & "' name='hdActivityID' id='hdActivityID' TabIndex='15' >")

            Response.Write("<input type='hidden' value='" & strMRPCostSheetID & "' name='hdAddCostSheetID' id='hdAddCostSheetID' TabIndex='15' >")

            Response.Write("</td>")
            Response.Write("<td  width='1%' class='BorderLeftSilver BorderTopSilver'>&nbsp;Color&nbsp;</td>")
            Response.Write("<td colspan='3'  class='BorderRightSilver BorderTopSilver  BorderLeftSilver questext'>")
            Response.Write("<input id='hdColortxt_O' name='hdColortxt_O' type='text' value='" & strColorName & "' readonly class='InputNoBorder'   style='width:100%' />")
            Response.Write("<input type='hidden' value='" & strColorID & "' name='hdSColorID_O' id='hdSColorID_O' TabIndex='15' >")
            Response.Write("</td>")

            Response.Write("</tr>")

            'Production Activity Tr in 7 Column

            'Item Detail Tr in 7 Column
            Response.Write("<tr id='exMRPItemDetail' name='exMRPItemDetail' height='22' " _
                         & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td  width='1%' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("<a id='A1' class='questext'>&nbsp;Item Code&nbsp;</a>")
            Response.Write("</td>")
            Response.Write("<td colspan='2'  class='BorderTopSilver  BorderLeftSilver questext'>")
            Response.Write("<a class='InputNoBorder AncHomePage' style='width:100%;' id='Anchor_Activity' name='Anchor_Activity' " & IIf(strItemID <> "", "href=javascript:jsCallMasterForm('SET','" & strItemID & "')", "") & " >")
            Response.Write("<input id='hdItemtxt_O' name='hdItemtxt_O' type='text' value='" & strItemDescr & "' readonly class='InputNoBorder AncHomePage'  style='width:100%' />")
            Response.Write("</a >")
            Response.Write("<input type='hidden' value='" & strItemID & "' name='hdItemID_O' id='hdItemID_O' TabIndex='15' >")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' class='BorderLeftSilver BorderTopSilver'>&nbsp;Size Group&nbsp;</td>")
            Response.Write("<td colspan='3' class='BorderRightSilver BorderTopSilver  BorderLeftSilver questext'>")
            Response.Write("<input id='hdSizeGrouptxt_O' name='hdSizeGrouptxt_O' type='text' value='" & strSizeGroup & "' readonly class='InputNoBorder' style='width:100%' />")
            Response.Write("<input type='hidden' value='" & strSizeGroupID & "' name='hdSizeGroupID_O' id='hdSizeGroupID_O' TabIndex='15' >")
            Response.Write("</td>")
            Response.Write("</tr>")
            'Item Detail Tr in 7 Column

            'Item AddOn Info Tr in 7 Column
            Response.Write("<tr id='exMRPItemDetail' name='exMRPItemDetail' height='22' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td  width='1%' class='BorderLeftSilver BorderTopSilver' valign='top'>")
            Response.Write("<a  id='A1' class='questext'>&nbsp;Item <br>Description&nbsp;</a>")
            Response.Write("</td>")
            Response.Write("<td colspan='2'  class='BorderTopSilver  BorderLeftSilver questext'>")
            Response.Write("<textarea id='txtItemAddOn_O' name='txtItemAddOn_O' TabIndex='13' rows='6' readonly PlaceHolder='Item Descripation' class='InputNoBorder questext2' style='width:95%' onblur='javascript:CheckTextAreaLength(this,2000)'>" & strItemAddOn & "</textarea>")
            Response.Write("</td>")
            Response.Write("<td colspan='4' valign='top' class='BorderRightSilver BorderTopSilver  BorderLeftSilver questext'>")

            'VPO_ItemOutputHdr_Qty()

            Response.Write("</td>")
            Response.Write("</tr>")
            'Item AddOn Info Tr in 7 Column


            Response.Write("<tr>")
            Response.Write("<td colspan='7' class='BorderTopSilver ElevenPX'>&nbsp;")
            Response.Write("</td></tr>")
            Response.Write("</table>")
        End Sub

        Protected Sub VPO_ItemOutputHdr_Qty()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "MRPItemQty")
            Response.Write("<table name='MRPItemQtyTable' id='MRPItemQtyTable' " _
                   & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                   & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -- Item Header --------------------------------------
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='1' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & "MRPItemQty" & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImgMRPItemQty' id='exImgMRPItemQty' />")
            Response.Write("&nbsp;<a id='aMRPItemQty' name='aMRPItemQty' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "MRPItemQty" & Chr(34) & ", true)'>")
            Response.Write("Item Qty</a>")
            Response.Write("</td>")
            Response.Write("<td id='exMRPItemQty' name='exMRPItemQty' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                           & " colspan='5' align='right' class='BorderTopSilver'>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td id='exMRPItemQtyNot' name='exMRPItemQtyNot' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                        & " colspan='5' align='right' class='BorderTopSilver'>&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='7' class='BorderTopSilver'>")
            Response.Write("</td></tr>")

            Response.Write("</table>")
        End Sub

        Protected Sub VPO_ItemMRPRef()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "MRPRef")
            Response.Write("<table name='exHdrVPOMRPRefTable' id='exHdrVPOMRPRefTable' " _
                   & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                   & " cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' -- Item Header --------------------------------------
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td colspan='1' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & "MRPRef" & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImgMRPRef' id='exImgMRPRef' />")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "MRPRef" & Chr(34) & ", true)'>")
            Response.Write("MRP Ref</a>")
            Response.Write("</td>")

            Response.Write("<td width=1%' align='center' valign='middle' class='BorderTopSilver'>")
            Response.Write("<input type='hidden' name='hdMRPRefID' id='hdMRPRefID' value='' /> ")
            Response.Write("<input type='hidden' name='hdMRPRef_Save' id='hdMRPRef_Save' value='' /> ")
            Response.Write("<input type='hidden' name='hdMRPRefstring' id='hdMRPRefstring' value='' /> ")
            Response.Write("<input type='button' name='btnMRPRef_AddRow' id='btnMRPRef_AddRow' onclick='MRPRef_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("</td>")

            Response.Write("<td id='exMRPRef' name='exMRPRef' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                           & " colspan='4' align='right' class='BorderTopSilver'>&nbsp;")

            'If blnAddMRPRef Then
            '    Response.Write("<a href='javascript:OpenItemHelp(" & Chr(34) & "MRP_VPO" & Trim(strVPOTypeID) & "" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMRPRefstring" & Chr(34) & "," & Chr(34) & "hdMRPRefID" & Chr(34) & "," & Chr(34) & "btnMRPRef_AddRow" & Chr(34) & ")' class='AncHomePage XXSmall' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select MRP Ref") & " >Add MRP Ref</a>")
            'End If

            'Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")

            Response.Write("</td>")
            Response.Write("<td id='exMRPRefNot' name='exMRPRefNot' " _
                        & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & ";'" _
                        & " colspan='4' align='right' class='BorderTopSilver'>&nbsp;")
            Response.Write("</td>")



            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")


            Response.Write("<tr id='exMRPRef' name='exMRPRef'>")
            Response.Write("<td colspan='6' valign='top' width='99%' class='BorderRightSilver BorderLeftSilver BorderTopSilver'>")


            Response.Write("<table name='MRPRef_Table' id='MRPRef_Table'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("<td colspan='1' valign='top' width='1%' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='7' class='BorderTopSilver ElevenPX'>&nbsp;")
            Response.Write("</td></tr>")
            Response.Write("</table>")
        End Sub


        'HTML Common Funtion For All VPO Type By Deepak 15 Oct,2014

        Protected Sub VPO_DetailPart()

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOItemDetails")

            Dim strCol1, strCol2 As String
            strCol2 = "" : strCol1 = ""

            If strVPOTypeID = "01" Then '12+3
                strCol1 = "5"
                strCol2 = "7"

            ElseIf strVPOTypeID = "11" Then '12+3
                strCol1 = "12"
                strCol2 = "9"
            End If



            Response.Write("<table name='exHdrVPOItemDetailsT' id='exHdrVPOItemDetailsT' " _
                   & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                   & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' -- Item Header --------------------------------------
            Response.Write("<tr class='silver' height='24px'>")
            Response.Write("<td colspan='" & strCol1 & "' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & "VPOItemDetails" & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImgVPOItemDetails' id='exImgVPOItemDetails' />")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOItemDetails" & Chr(34) & ", true)'>")
            Response.Write("Material Details</a>")
            Response.Write("</td>")



            Response.Write("<td id='exVPOItemDetails' name='exVPOItemDetails' " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='" & strCol2 & "' align='right' class='BorderTopSilver'>&nbsp;")


            If blnAddMRPRef Then
                If strVPOTypeID = "11" Then
                    Response.Write("<a href='javascript:OpenItemHelp(" & Chr(34) & "MRP_VPO" & Trim(strVPOTypeID) & "" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMRPRefID" & Chr(34) & "," & Chr(34) & "hdMRPRefStr" & Chr(34) & "," & Chr(34) & "btnMRPRefAddRow" & Chr(34) & ")' class='AncHomePage XXSmall' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Add Material From MRP") & " >Add Material From MRP</a>")
                Else
                    Response.Write("<a href='javascript:OpenItemHelp(" & Chr(34) & "MRP_VPO" & Trim(strVPOTypeID) & "" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMRPRefStr_01" & Chr(34) & "," & Chr(34) & "hdMRPRefID_01" & Chr(34) & "," & Chr(34) & "btnMRPRefAddRow_01" & Chr(34) & ")' class='AncHomePage XXSmall' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Add Material From MRP") & " >Add Material From MRP</a>")
                End If

                Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>")
                Response.Write("<input type='hidden' name='hdMRPRefID_01' id='hdMRPRefID_01' value='' /> ")
                Response.Write("<input type='hidden' name='hdMRPRefStr_01' id='hdMRPRefStr_01' value='' /> ")

                Response.Write("<input type='button' name='btnMRPRefAddRow_01' id='btnMRPRefAddRow_01' onclick='OnMRPHelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            End If
            Response.Write("<input type='hidden' name='hdMRPRefID' id='hdMRPRefID' value='' /> ")
            Response.Write("<input type='hidden' name='hdMRPRefStr' id='hdMRPRefStr' value='' /> ")

            Response.Write("<input type='button' name='btnMRPRefAddRow' id='btnMRPRefAddRow' onclick=javascript:MRPHelpSelected(" & Chr(34) & Trim(strVPOTypeID) & Chr(34) & ") style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdVPOSave' id='hdVPOSave' value='' /> ")

            If blnAddMaterial Then
                If strVPOTypeID = "01" Then
                    Response.Write("<a href='javascript:OpenMaterialHelp(" & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMaterialtxt" & Chr(34) & ", " & Chr(34) & "hdMaterialID" & Chr(34) & ")' class='AncHomePage XXSmall' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Add Material") & " >Add Material</a>")
                    Response.Write("<input type='hidden' name='hdMaterialID' id='hdMaterialID' value='' /> ")
                    Response.Write("<input type='text' name='hdMaterialtxt' id='hdMaterialtxt' value='' class='InputNoBorder' style='height:0px;width:0px;'  onfocus='AddNewMaterial_HelpSelected(" & Val(strVPOTypeID) & ")'/> ")
                Else
                    Response.Write("<a href='javascript:OpenMaterialHelp(" & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMaterialtxt" & Chr(34) & ", " & Chr(34) & "hdMaterialID" & Chr(34) & ")' class='AncHomePage XXSmall' >Add Material</a>")
                    ' Response.Write("<a href=javascript:CallForm('ADDVPO') class='AncHomePage XXSmall' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Add Material") & " >Add Material</a>")
                    Response.Write("<input type='hidden' name='hdMaterialID' id='hdMaterialID' value='' /> ")
                    Response.Write("<input type='text' name='hdMaterialtxt' id='hdMaterialtxt' value='' class='InputNoBorder' style='height:0px;width:0px;'  onfocus='AddMat_HelpSelected_11(" & Val(strVPOTypeID) & ")'/> ")
                End If

                'Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;&nbsp;")
            End If



            Response.Write("</td>")

            Response.Write("<td id='exVPOItemDetailsNot' name='exVPOItemDetailsNot' " _
                         & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                         & " colspan='" & strCol2 & "' align='right' class='BorderTopSilver'>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")
            Response.Write("</tr>")

            If strVPOTypeID = "01" Then
                Response.Write("<tr id='exVPOItemDetails' name='exVPOItemDetails' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td align='left' colspan='15' width='100%' valign='top'>")
                Response.Write("<table name='VPOTable_Tbl_01' id='VPOTable_Tbl_01'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
                Response.Write("</table>")
                Response.Write("</td>")
                Response.Write("</tr>")
            ElseIf strVPOTypeID = "11" Then
                Response.Write("<tr id='exVPOItemDetails' name='exVPOItemDetails' " _
                        & " style='height:22px;display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td colspan='22'>")
                Response.Write("<table name='VPOTable_Tbl_" & strVPOTypeID & "' id='VPOTable_Tbl_" & strVPOTypeID & "' cellspacing='0' cellpadding='0' width='100%' border='0'></table>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If


            Response.Write("<tr id='exVPOItemDetails' name='exVPOItemDetails'>")
            Response.Write("<td colspan='" & Val(strCol1) + Val(strCol2) & "' width='100%'>")

            Response.Write("</td></tr>")
            Response.Write("<tr >")
            Response.Write("<td colspan='" & Val(strCol1) + Val(strCol2) & "' width='100%' class='BorderTopSilver ElevenPX'>&nbsp;")
            Response.Write("</td></tr>")
            Response.Write("</table>")

        End Sub
        'HTML Common Funtion For All VPO Type By Deepak 15 Oct,2014



        Public Sub DisplayRemarks()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPORemark")
            Response.Write("<table name='exHdrPORemarks' id='exHdrPORemarks' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "VPORemark" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgVPORemark' id='exImgVPORemark' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPORemark" & Chr(34) & ")'>")
            Response.Write("Remarks</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exVPORemark' name='exVPORemark' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderLeftSilver BorderRightSilver silver'>")

            If intMode = 2 Then
                Response.Write("<textarea id='txtVPORemarks' PlaceHolder='Enter Remark' name='txtVPORemarks' TabIndex='189' rows='5' class='inputNoBorder questext2' style='width:100%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(dtHdr.Rows(0).Item("VPORemark"), "'", "&#039;") & "</textarea>")
            End If

            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub

        Protected Sub DisplayVPOCalculation()
            Dim TotalValue As Decimal = 0
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOCalculation")
            Response.Write("<table name='exHdrVPOCalculation_TBL' id='exHdrVPOCalculation_TBL' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' -- Item Header --------------------------------------
            Response.Write("<tr class='silver' height='22'>")

            Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & "VPOCalculation" & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImgVPOCalculation' id='exImgVPOCalculation' />")
            Response.Write("&nbsp;<a id='aVPOCalculation' name='aVPOCalculation' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOCalculation" & Chr(34) & ", true)'>")
            Response.Write("SPO Calculation</a>")
            Response.Write("</td>")



            Response.Write("<td " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            Response.Write("</td>")



            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")

            Response.Write("</tr>")


            Response.Write("<tr id='exVPOCalculation' name='exVPOCalculation' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td colspan='6' width='100%' valign='top' class='BorderBottomSilver BorderRightSilver BorderLeftSilver' >")

            Response.Write("<table width='100%' border='0' cellspacing='0' cellpadding='0'><tr><td width='55%' align='center' valign='top'>")

            'Taxes Calculation
            DisplayHTMLTaxesCal(strTaxesCalculation)
            'Taxes Calculation


            Response.Write("</td><td width='45%' align='center' valign='top' class='BorderLeftSilver'>")

            'Advance Payment
            DisplayAdvancePayment("AdvancePayment", "Advance Payment")
            'Advance Payment

            Response.Write("</td></tr></table>")


            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr id='exVPOCalculation' name='exVPOCalculation' style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")
            Response.Write("<td colspan='6' width='100%' class='BorderLeftSilver BorderRightSilver yellow Bold'>")


            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'><tr height='22px'>")
            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            TotalValue = IIf(strVPOTypeID = "31", CalculateTotalAmount(), 0)
            Response.Write("&nbsp;Total Value:<input id='txtVPOValue' name='txtVPOValue' value='" & Val(TotalValue) & "' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Tax:<input id='txtVPOTotalTax' name='txtVPOTotalTax' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")


            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Total Amount:<input id='txtValueTotalAmount' name='txtValueTotalAmount' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Advance:<input id='txtVPOAdvance' name='txtVPOAdvance' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")

            Response.Write("<td class='questext2 Bold BorderLeftSilver'>")
            Response.Write("&nbsp;Due Amount:<input id='txtVPODueAmt' name='txtVPODueAmt' value='0' readonly class='InputNoBorder questext2 yellow Bold' style='text-align:Right' type='text'>")
            Response.Write("</td>")
            Response.Write("</tr></table>")

            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td colspan='6' width='100%' class='BorderTopSilver ElevenPX'>&nbsp;")
            Response.Write("</td></tr>")

            Response.Write("</table>")
        End Sub

        Protected Sub DisplayAdvancePayment(ByVal sSectionName As String, ByVal sSectionHeading As String)
            Dim iSAdvancePayment As Integer = 0
            Dim intShowNoShow As FrontCommon.FormContentShow
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            Response.Write("<table  cellspacing='0' cellpadding='0' width='80%' border='0'>")

            Response.Write("<tr height='22'>")

            Response.Write("<td colspan='2'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImg" & sSectionName & "' id='exImg" & sSectionName & "' />")


            iSAdvancePayment = Val(dtHdr.Rows(0).Item("IsAdvPayment"))
            Response.Write("&nbsp;<a id='txtCal' name='txtCal' class='questions' href='javascript:ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
            Response.Write("" & sSectionHeading & "</a>")
            Response.Write("<input type='checkbox' id='ChkAPayment' name='ChkAPayment' " & IIf(iSAdvancePayment > 0, " checked ", "") & " value='" & iSAdvancePayment & "' onchange='javascript:AdvancePaymentCalculation()' >")
            Response.Write("</td>")



            Response.Write("<td id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                            & " style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='2' align='right' class=''>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td align='right' valign='top'>")


            Response.Write("</td>")

            Response.Write("</tr>")


            Response.Write("<tr id='ex" + sSectionName + "' name='ex" + sSectionName + "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")


            Response.Write("<td nowrap colspan = '5' width='100%' align='center' valign='top' >")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'> ")

            Response.Write("<tr height='24x'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Payment Mode")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")
            Response.Write("<select id='cboPaymentMode' name='cboPaymentMode' class='InputBorder questext2' style='width: 53%; font-size: x-small; height: 22px; visibility: visible;' onchange=javascript:SetComboBoxByID('" & "cboPaymentMode" & "','" & "hdPaymentModeID" & "');>")
            Response.Write("</select>")
            Response.Write("<input type='hidden' name='hdPaymentModeID' id='hdPaymentModeID' value='" & Trim(dtHdr.Rows(0).Item("AdvPayment_ID")) & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='24'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Ref Name:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write("<input type='text' name='txtAPaymentName' id='txtAPaymentName' value='" & Trim(dtHdr.Rows(0).Item("AdvPayment_Name")) & "' class='InputBorder questext2' style='width: 50%;' maxlength='20' />")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='24'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Ref No:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write("<input type='text' name='txtAPaymentNo' id='txtAPaymentNo' value='" & Trim(dtHdr.Rows(0).Item("AdvPayment_No")) & "' class='InputBorder questext2' style='width: 50%;' maxlength='20' />")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='24'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Payment Date:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write(FrontObject.GetC1DateTextHTML("txtAPaymentDate", "hdAPaymentDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("AdvPayment_Date")), True, iReadonlyMode > 0, ImgTitle:="Payment Date", TxtTitle:="Payment Date"))


            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='24'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Amount:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write("<input type='text' name='txtAPayment' id='txtAPayment' value='" & Val(dtHdr.Rows(0).Item("AdvPayment_Amt")) & "' class='InputBorder questext2'  style='width:103px' onchange='javascript:AdvancePaymentCalculation()' onblur='javascript:AdvancePaymentCalculation()' maxlength='10' />")

            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr height='22'>")
            Response.Write("<td class='questext2 BorderRight BorderTop BorderLeft'>")
            Response.Write("&nbsp;Remark:")
            Response.Write("</td>")
            Response.Write("<td class='BorderRight BorderTop'>")

            Response.Write("<textarea  name='txtAPaymentRemark' id='txtAPaymentRemark' value='" & Trim(dtHdr.Rows(0).Item("AdvPayment_Remark")) & "' class='InputBorder questext2' style='width: 53%'  rows='3' maxlength='50' ></textarea>")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("</table>")

            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td colspan='4' width='100%' class='BorderBottom'>")

            Response.Write("</td></tr>")

            Response.Write("</table>")
            Response.Write("<br>")
        End Sub

        Protected Sub DisplayHTMLTaxesCal(ByVal sSectionName As String)
            Dim intShowNoShow As FrontCommon.FormContentShow
            'intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            intShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sSectionName)
            Response.Write("<table  cellspacing='0' cellpadding='1' width='90%' border='0'>")

            Response.Write("<tr height='22'>")

            Response.Write("<td colspan='2'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImg" & sSectionName & "' id='exImg" & sSectionName & "' />")



            Response.Write("&nbsp;<a id='txtCal' name='txtCal' class='questions' href='javascript:ShowTree(" & Chr(34) & sSectionName & Chr(34) & ", true)' style='Font-Weight:" & IIf(intShowNoShow = FrontCommon.FormContentShow.Expand, "Bold", "normal") & ";'>")
            Response.Write("Taxes Calculation</a>")
            Response.Write("</td>")



            Response.Write("<td id='ex" & sSectionName & "' name='ex" & sSectionName & "' " _
                            & " style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='2' align='right' class=''>&nbsp;")

            Response.Write("</td>")

            Response.Write("<td align='right' valign='top'>")

            Response.Write("<input type='hidden' name='hdID_" & sSectionName & "' id='hdID_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdTxt_" & sSectionName & "' id='hdTxt_" & sSectionName & "' />")
            Response.Write("<input type='hidden' name='hdSave_" & sSectionName & "' id='hdSave_" & sSectionName & "' />")

            Response.Write("<input type='button' name='btnSelected_" & sSectionName & "' id='btnSelected_" & sSectionName & "' " _
                              & " onclick='Section_HelpSelected(" & Chr(34) & sSectionName & Chr(34) & ")' style='width:0px;height:0px;visibility:hidden;' />")

            Response.Write("<img title='Add New' style='cursor: pointer' onclick='javascript:jsOpenHelp(" & Chr(34) & "1022" & Chr(34) & "," & Chr(34) & "hdTxt_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "hdID_" & sSectionName & "" & Chr(34) & "," & Chr(34) & "btnSelected_" & sSectionName & "" & Chr(34) & ")' " _
                   & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' " _
                   & " alt='Select Taxes Type' name='imgHelp' />&nbsp;")


            Response.Write("<img title='Configuration' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "115" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                & " alt='Configure Taxes' name='imgHelp' />")

            Response.Write("</td>")

            Response.Write("</tr>")



            Response.Write("<tr id='ex" + sSectionName + "' name='ex" + sSectionName + "' style='display: " & IIf(intShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "' >")

            Response.Write("<td nowrap colspan = '5' align='left' valign='top'>")

            Response.Write("<table id='TBL_" + sSectionName + "' name='TBL_" + sSectionName + "' cellspacing='0' cellpadding='1' width='100%' border='0'></table> ")

            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("</table>")
            Response.Write("<br>")
        End Sub

        Protected Sub DisplayVPOTermsAndConditions(ByVal sTypeName As String, ByVal sHeading As String)
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, sTypeName)

            Response.Write("<table name='exHdr" & sTypeName & "_TBL' id='exHdr" & sTypeName & "_TBL' " _
            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
            & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' -- Item Header --------------------------------------
            Response.Write("<tr class='silver' height='22'>")

            Response.Write("<td colspan='2' class='BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
             " onclick='ShowTree(" & Chr(34) & sTypeName & Chr(34) & ", true)' " & _
             " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                     & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
             " name='exImg" & sTypeName & "' id='exImg" & sTypeName & "' />")
            Response.Write("&nbsp;<a id='a" & sTypeName & "' name='a" & sTypeName & "' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & sTypeName & Chr(34) & ", true)'>")
            Response.Write("" & sHeading & "</a>")
            Response.Write("</td>")



            Response.Write("<td " _
                            & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'" _
                            & " colspan='3' align='right' class='BorderTopSilver'>&nbsp;")

            Response.Write("</td>")



            Response.Write("<td width=1%' align='center' valign='middle' class='BorderRightSilver BorderLeftWhite BorderTopSilver'>")
            Response.Write("<a href='#Top' class='AncHomePage XXSmall'>Top</a></td>")

            Response.Write("</tr>")


            Response.Write("<tr id='ex" & sTypeName & "' name='ex" & sTypeName & "' " _
                           & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td colspan='6' width='100%' valign='top' class='BorderBottomSilver BorderRightSilver BorderLeftSilver' >")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'><tr>")

            Response.Write("<td align='left' width='80%' valign='top'><table id='TBL_" + sTypeName + "' name='TBL_" + sTypeName + "' cellspacing='0' cellpadding='1' width='100%' border='0'></table></td>")
            Response.Write("<td align='center' width='20%' valign='top'>")

            Response.Write("<img title='Add Terms & Conditions' style='cursor: pointer' " _
                 & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' onclick=javascript:jsOpenHelp('1025'," & Chr(34) & "hdText_" & sTypeName & Chr(34) & "," & Chr(34) & "hdID_" & sTypeName & Chr(34) & "," & Chr(34) & "btnSelected_" & sTypeName & Chr(34) & ") " _
                 & " alt='Select Terms & Conditions' name='imgHelp' />&nbsp;")


            Response.Write("<img title='Configuration Terms & Conditions' style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "155" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                & " alt='Configure Terms & Conditions' name='imgHelp' />")


            Response.Write("<br><input type='button' id='btn_Up_" & sTypeName & "' name='btn_Up_" & sTypeName & "'  value='Up' class='InputButtonBorder XXSmall' style='width:60px'  onclick=javascript:TermACond_ShuffleRow(-1," & Chr(34) & sTypeName & Chr(34) & ") />")
            Response.Write("<br><input type='button' id='btn_Down_" & sTypeName & "' name='btn_Down_" & sTypeName & "'  value='Down' class='InputButtonBorder XXSmall' style='width:60px'  onclick=javascript:TermACond_ShuffleRow(1," & Chr(34) & sTypeName & Chr(34) & ") />")
            Response.Write("<input type='hidden' id='hdText_" & sTypeName & "' name='hdText_" & sTypeName & "' value='' />")
            Response.Write("<input type='hidden' id='hdID_" & sTypeName & "' name='hdID_" & sTypeName & "' value='' />")
            Response.Write("<input type='hidden' id='hdSave_" & sTypeName & "' name='hdSave_" & sTypeName & "' value='' />")
            Response.Write("<br><input type='button' id='btnSelected_" & sTypeName & "' name='btnSelected_" & sTypeName & "' style='width:0px;height:0px;visibility:hidden;' onclick=javascript:TermACond_HelpSelected(" & Chr(34) & sTypeName & Chr(34) & ") /> ")
            Response.Write("</td>")
            Response.Write("</tr></table>")

            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr >")
            Response.Write("<td colspan='6' width='100%' class='BorderTopSilver ElevenPX'>&nbsp;")
            Response.Write("</td></tr>")

            Response.Write("</table>")
        End Sub

#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region "JavaScript_11"
        Protected Function BuildClientSideScript_11() As String
            Dim i, IsMRPRef As Integer
            Dim strSomeScript, sRWString, sMRpstring, St_chlQty As String
            Dim dr_chl() As DataRow
            St_chlQty = "0"
            strSomeScript = "" : sRWString = "" : sMRpstring = "" : IsMRPRef = 0
            strSomeScript = FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False) & vbNewLine
            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProcessOrder", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/ProcessOrder.js")
            strSomeScript &= "VPO_setVars_11(0, " & CommonFxn.User.ScreenType & ", " & IsApprovalStatus & ");" & vbNewLine


            If IsNothing(dtVPODtl) Then Return ""
            If dtVPODtl.Rows.Count > 0 Then
                For i = 0 To dtVPODtl.Rows.Count - 1
                    St_chlQty = "0"
                    dr_chl = dt_ChallanDtl.Select("VPOItemDtlID='" & Trim(dtVPODtl.Rows(i).Item("pRowID")) & "'")
                    If dr_chl.Length > 0 Then
                        St_chlQty = dr_chl(0).Item("RQty")
                    End If
                    sRWString = RawMaterialString_11(Trim(dtVPODtl.Rows(i).Item("pRowID")))
                    sMRpstring = MRP_RefString_11(Trim(dtVPODtl.Rows(i).Item("pRowID")))
                    IsMRPRef = IIf(sMRpstring <> "", 1, 0)
                    strSomeScript &= "VPO_AddMaterial_11( " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("pRowID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("ItemID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_No")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_Name")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_CatID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_CatDs")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_AddOn")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_CUnitID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("PurUnit")) & "', " _
               & " " & Val(dtVPODtl.Rows(i).Item("IsColor")) & ", " _
               & " " & Val(dtVPODtl.Rows(i).Item("IsSize")) & ", " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_ColorID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_ColorDs")) & "', " _
               & " " & Val(dtVPODtl.Rows(i).Item("Mat_Width")) & ", " _
               & " " & Val(dtVPODtl.Rows(i).Item("Mat_OrderQty")) & ", " _
               & " " & Val(dtVPODtl.Rows(i).Item("TotalAmount")) & ", " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_DPlace")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_DPlaceID")) & "', " _
               & " '" & CommonFxn.DateCheck.DateToString(dtVPODtl.Rows(i).Item("Mat_DelvDate")) & "', " _
               & " " & Val(St_chlQty) & ", " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("GSM")) & "', " _
               & " " & Val(dtVPODtl.Rows(i).Item("IsGSMApplicable")) & ", " _
               & " '" & sRWString & "'," & IsMRPRef & ",'" & sMRpstring & "',1);" & vbNewLine
                Next
            End If

            ' ----------------------------------------------------------------------------------------------


            Return strSomeScript
        End Function

        Protected Function RM_PR_String_11(ByVal sVPORM_RowID As String) As String
            Dim sRW_PR As String
            Dim RW_PR_DR() As DataRow
            sRW_PR = ""
            RW_PR_DR = dt_RMat_Process.Select("VPORawMatID='" & sVPORM_RowID & "'")
            For PR = 0 To RW_PR_DR.Length - 1
                If Val(RW_PR_DR(PR).Item("InsertUpdateFlag")) > 0 Then Continue For
                If sRW_PR <> "" Then sRW_PR &= "!"
                sRW_PR &= Val(RW_PR_DR(PR).Item("IsSelected")) '0
                sRW_PR &= "^" & Trim(RW_PR_DR(PR).Item("pRowID")) '1
                sRW_PR &= "^" & Trim(RW_PR_DR(PR).Item("ProcessID")) '2
                sRW_PR &= "^" & Trim(RW_PR_DR(PR).Item("ProcessDescr")) '3
                sRW_PR &= "^" & Trim(RW_PR_DR(PR).Item("AddOnInfo")) '4
                sRW_PR &= "^" & Val(RW_PR_DR(PR).Item("Rate")) '5
                sRW_PR &= "^" & Val(RW_PR_DR(PR).Item("WastePage")) '6
                sRW_PR &= "^" & Val(RW_PR_DR(PR).Item("TotalValue")) '7
                sRW_PR &= "^" & Val(RW_PR_DR(PR).Item("MRPRefRate")) '8
                sRW_PR &= "^" & Val(RW_PR_DR(PR).Item("MRPRefWastePage")) '9
                sRW_PR &= "^" & Val(RW_PR_DR(PR).Item("PRMasterRate")) '10 PRMasterRate
            Next
            '
            Return sRW_PR
        End Function

        Protected Function RawMaterialString_11(ByVal sVPODtl_ID As String) As String
            Dim sRW, sRW_RowID, sRMat_PRList As String
            Dim RW_DR() As DataRow
            If IsNothing(dt_RawMaterial) Then Return ""
            sRW = "" : sRW_RowID = "" : sRMat_PRList = ""
            RW_DR = dt_RawMaterial.Select("VPOItemDtlID='" & sVPODtl_ID & "'")
            For R = 0 To RW_DR.Length - 1
                If Val(RW_DR(R).Item("InsertUpdateFlag")) > 0 Then Continue For
                sRW_RowID = RW_DR(R).Item("pRowID")
                sRMat_PRList = RM_PR_String_11(sRW_RowID)
                If sRW <> "" Then sRW &= "|"
                sRW &= Val(RW_DR(R).Item("recEnable")) '0
                sRW &= "~" & Trim(RW_DR(R).Item("pRowID")) '1
                sRW &= "~" & Trim(RW_DR(R).Item("RMaterialID")) '2
                sRW &= "~" & Trim(RW_DR(R).Item("RMat_Name")) '3
                sRW &= "~" & Trim(RW_DR(R).Item("RMat_No")) '4
                sRW &= "~" & Trim(RW_DR(R).Item("RMat_CatID")) '5
                sRW &= "~" & Trim(RW_DR(R).Item("RMat_CatDS")) '6
                sRW &= "~" & Val(RW_DR(R).Item("IsColor")) '7
                sRW &= "~" & Val(RW_DR(R).Item("IsSize")) '8
                sRW &= "~" & Trim(RW_DR(R).Item("ColorID")) '9
                sRW &= "~" & Trim(RW_DR(R).Item("ColorDS")) '10
                sRW &= "~" & Val(RW_DR(R).Item("Width")) '11
                sRW &= "~" & Trim(RW_DR(R).Item("CUnitID")) '12
                sRW &= "~" & Trim(RW_DR(R).Item("PUnitID")) '13
                sRW &= "~" & Val(RW_DR(R).Item("QtyCalType")) '14
                sRW &= "~" & Val(RW_DR(R).Item("QtyCalValue")) '15
                sRW &= "~" & Val(RW_DR(R).Item("TQty")) '16
                sRW &= "~" & Val(RW_DR(R).Item("IssueQty")) '17
                sRW &= "~" & Trim(RW_DR(R).Item("IssuePlaceID")) '18
                sRW &= "~" & Trim(RW_DR(R).Item("IssuePlace")) '19
                sRW &= "~" & CommonFxn.DateCheck.DateToString(RW_DR(R).Item("IssueDate")) & " " '20
                sRW &= "~" & Val(RW_DR(R).Item("StockQty")) '21
                sRW &= "~" & Val(RW_DR(R).Item("IssuedQty")) '22
                sRW &= "~" & Trim(sRMat_PRList) '23
            Next

            Return sRW
        End Function

        Protected Function MRP_RefString_11(ByVal sVPOMat_RowID As String) As String
            Dim sRW_PR As String
            Dim DR() As DataRow
            sRW_PR = ""
            DR = dt_Mat_MRPRef.Select("VPOItemDtlID='" & sVPOMat_RowID & "'")
            For MRP = 0 To DR.Length - 1
                If sRW_PR <> "" Then sRW_PR &= "|"
                sRW_PR &= Trim(DR(MRP).Item("MRPRef_RowID")) '0
                sRW_PR &= "~" & Trim(DR(MRP).Item("CS_RowID")) '1
                sRW_PR &= "~" & Trim(DR(MRP).Item("MRPNo")) '3
                sRW_PR &= "~" & Trim(DR(MRP).Item("AddOnInfo")) '4
                sRW_PR &= "~" & Val(DR(MRP).Item("Ref_Qty")) '5
                sRW_PR &= "~" & Trim(DR(MRP).Item("POItemDtlID")) '6
                sRW_PR &= "~" & Trim(DR(MRP).Item("ActualRefQty")) '7
            Next
            '
            Return sRW_PR
        End Function
#End Region

#Region "JavaScript_01"
        Protected Function BuildClientSideScript_01() As String
            Dim i As Integer
            Dim strSomeScript, St_chlQty As String
            Dim dr_chl() As DataRow
            strSomeScript = "" : St_chlQty = "0"
            strSomeScript = FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False) & vbNewLine


            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("AddMaterial", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/AddMaterial.js")

            strSomeScript &= " Material_01_setVars(2, " & CommonFxn.User.ScreenType & ", " & IsApprovalStatus & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------


            ' --- Put Data --------------------------------------------------------------------------------- 

            If IsNothing(dtVPODtl) Then Return ""
            If dtVPODtl.Rows.Count > 0 Then
                For i = 0 To dtVPODtl.Rows.Count - 1
                    St_chlQty = "0"
                    dr_chl = dt_ChallanDtl.Select("VPOItemDtlID='" & Trim(dtVPODtl.Rows(i).Item("pRowID")) & "'")
                    If dr_chl.Length > 0 Then
                        St_chlQty = dr_chl(0).Item("RQty")
                    End If
                    strSomeScript &= "AddMaterial_01_AddNew( " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("pRowID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("ItemID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_No")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_TypeID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_CatID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_Name")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_AddOn")) & "', " _
               & " " & Val(dtVPODtl.Rows(i).Item("IsColor")) & ", " _
               & " " & Val(dtVPODtl.Rows(i).Item("IsSize")) & ", " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_ColorID")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_ColorDs")) & "', " _
               & " " & Val(dtVPODtl.Rows(i).Item("Mat_Width")) & ", " _
               & " " & Val(dtVPODtl.Rows(i).Item("OrderQTy")) & ", " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_CUnitID")) & "', " _
                & " '" & Trim(dtVPODtl.Rows(i).Item("CUnit")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("PurUnit")) & "', " _
               & " " & Val(dtVPODtl.Rows(i).Item("ItemPrice")) & ", " _
                & " " & Val(dtVPODtl.Rows(i).Item("TotalAmount")) & ", " _
                 & " " & Val(St_chlQty) & ", " _
                  & " '" & CommonFxn.DateCheck.DateToString(dtVPODtl.Rows(i).Item("Mat_DelvDate")) & "', " _
                   & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_DPlaceID")) & "', " _
                     & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_DPlace")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("Mat_DPlaceType")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("MRPRef")) & "', " _
               & " '" & Trim(dtVPODtl.Rows(i).Item("ISMRPRef")) & "', " _
               & " " & Val(dtVPODtl.Rows(i).Item("ISMRPQTY")) & ", " _
               & " " & Val(dtVPODtl.Rows(i).Item("ISMRPRate")) & ", " _
               & " " & Val(dtVPODtl.Rows(i).Item("MatRate")) & ", " _
               & " 1);" & vbNewLine
                Next
            End If

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "Material_01_SetIndex(Material_01_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region

#Region "JavaScript_31_36"
        Protected Function BuildClientSideScript_MRPRef() As String
            Dim iLoop, i_In, i_Out As Integer
            Dim strSomeScript, St_chlQty As String
            St_chlQty = ""
            Dim dr_chl() As DataRow
            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("MRPRefEntry_JWO", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/MRPRefEntry_JWO.js")
            strSomeScript &= "MRPRef_setVars(2, " & CommonFxn.User.ScreenType & ", " & IsApprovalStatus & ",'" & strVPOTypeID & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data --------------------------------------------------------------------------------- 
            If IsNothing(dtMRPRef_JWO) Then Return ""

            For iLoop = 0 To dtMRPRef_JWO.Rows.Count - 1
                Dim strMRPrefpRowID, strMRPrefInput, strMRPrefOutput As String
                Dim dr_I(), dr_O() As DataRow
                strMRPrefInput = "" : strMRPrefOutput = "" : strMRPrefpRowID = ""

                If dtMRPRef_JWO.Rows(iLoop).Item("pRowID").ToString() <> "" Then



                    strMRPrefpRowID = Trim(dtMRPRef_JWO.Rows(iLoop).Item("pRowID"))

                    dr_I = dtMRPRef_I_JWO.Select("VPOMRPRefID='" & strMRPrefpRowID & "'")
                    strMRPrefInput = ""

                    'Replace(Replace(Replace(dtItem.Rows(intLoop).Item("ItemDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />")
                    If dr_I.Length > 0 Then
                        For i_In = 0 To dr_I.Length - 1
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("MRPInputMaterialID")) & "~" 'MRPInputMaterial Table RowID ID Index 0
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("MaterialID")) & "~" 'Material ID Index 1
                            strMRPrefInput &= "" & Trim(Replace(Replace(Replace(dr_I(i_In).Item("ItemDescr"), "'", "&#39;"), Chr(10), ""), Chr(13), "<br />")) & "~" 'Item Descr Index 2
                            'strMRPrefInput &= "" & Trim(dr_I(i_In)("ItemDescr")) & "~" 'Item Descr Index 2
                            strMRPrefInput &= "" & Val(dr_I(i_In)("Qty")) & "~" 'Item Descr Qty 3
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("CUnitID")) & "~" 'Item Consumation Unit ID Index 4
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("CUnitName")) & "~" 'Item Consumation Unit Index 5
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("numVal1")) & "~" 'Item Or Material Descr Index 6
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("IssuePlaceID")) & "~" 'IssuePlace ID 7
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("IssuePlace")) & "~" 'IssuePlace 8
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("ItemTypeID")) & "~" 'ItemTypeID 9
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("CategoryID")) & "~" 'CategoryID 10
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("ColorID")) & "~" 'ColorID 11
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("ColorDS")) & "~" 'ColorDS 12
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("SizeID")) & "~" 'SizeID 13
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("SizeDS")) & "~" 'SizeDS 14
                            strMRPrefInput &= "" & Val(dr_I(i_In)("StockQty")) & "~" 'StockQty 15
                            strMRPrefInput &= "" & Trim(dr_I(i_In)("VPOOutputpRowID")) & "~" 'VPO Input RowID 16
                            strMRPrefInput &= "" & Val(dr_I(i_In)("IssuedQty")) & "~" 'Issued Qty 17
                            strMRPrefInput &= "~" 'Blank 18
                            strMRPrefInput &= "" & Val(dr_I(i_In)("TQTY")) - Val(dr_I(i_In)("REMQTY")) & "~" 'Total Rem Qty 19
                            strMRPrefInput &= "" & Val(dr_I(i_In)("TQTY")) & "~" 'Total Qty 20
                            strMRPrefInput &= "" & Val(dr_I(i_In)("IsColor")) & "~" 'Total Qty 21
                            strMRPrefInput &= "" & Val(dr_I(i_In)("IsSize")) & "~" 'Total Qty 22
                            strMRPrefInput &= "" & Val(dr_I(i_In)("MatWidth")) & "~" 'Total Qty 23
                            strMRPrefInput &= ")("
                        Next
                    End If

                    'Output Material
                    dr_O = dtMRPRef_O_JWO.Select("VPOMRPRefID='" & strMRPrefpRowID & "'")
                    If dr_O.Length > 0 Then
                        For i_Out = 0 To dr_O.Length - 1
                            St_chlQty = "0"
                            dr_chl = dt_ChallanDtl.Select("VPOInputItemDtlID='" & Trim(dr_O(i_Out)("VPOOutputpRowID")) & "'")
                            If dr_chl.Length > 0 Then
                                St_chlQty = dr_chl(0).Item("RQty")
                            End If
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("MRPOutPutMaterialID")) & "~" 'MRPOutputMaterial ID Index 0
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("MaterialID")) & "~" 'Material ID Index 1
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("ItemDescr")) & "~" 'Item Descr Index 2
                            strMRPrefOutput &= "" & Val(dr_O(i_Out)("Qty")) & "~" 'Item Descr Index 3
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("CUnitID")) & "~" 'Item Descr Index 4
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("CUnitName")) & "~" 'Item Descr Index 5
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("AddOnInfo")) & "~" 'Item Descr Index 6
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("DelvPlaceID")) & "~" 'DelvPlace ID 7
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("DelvPlace")) & "~" 'DelvPlace 8
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("ItemTypeID")) & "~" 'ItemTypeID ID 9
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("CategoryID")) & "~" 'CategoryID 10
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("ColorID")) & "~" 'ColorID 11
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("ColorDS")) & "~" 'ColorDS 12
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("SizeID")) & "~" 'SizeID 13
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("SizeDS")) & "~" 'SizeDS 14
                            strMRPrefOutput &= "" & Val(dr_O(i_Out)("IsGSMApplicable")) & "~" 'SizeDS 15
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("GSM")) & "~" 'SizeDS 16
                            strMRPrefOutput &= "" & St_chlQty & "~" 'Rec Qty 17
                            strMRPrefOutput &= "" & Trim(dr_O(i_Out)("VPOOutputpRowID")) & "~" 'VPO Output RowID 18
                            strMRPrefOutput &= "" & Val(dr_O(i_Out)("TQTY")) - Val(dr_O(i_Out)("REMQTY")) & "~" 'Total Rem Qty Index 19
                            strMRPrefOutput &= "" & Val(dr_O(i_Out)("TQTY")) & "~" 'Total Qty Index 20mo
                            strMRPrefOutput &= "" & Val(dr_O(i_Out)("IsColor")) & "~" 'IsColor 21
                            strMRPrefOutput &= "" & Val(dr_O(i_Out)("IsSize")) & "~" 'IsSize 22
                            strMRPrefOutput &= ")("
                        Next
                    End If
                    'Output Material


                    'POItemDtlID
                    strSomeScript &= "VPO_MRPRef_AddNew( " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("POMRPHdrID")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("POMRPHdrID")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("POItemDtlID")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("MRPCostSheetID")) & "', " _
                        & " '" & FrontObject.removeZeros(Trim(dtMRPRef_JWO.Rows(iLoop).Item("MRPCostSheetID")), 3) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("ActivityID")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("Activity")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("AddOnInfo")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("IntroCode")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("ItemID")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("ColorName")) & "', " _
                        & " '" & Trim(dtMRPRef_JWO.Rows(iLoop).Item("SizeGroup")) & "',0, " _
                        & " " & Val(dtMRPRef_JWO.Rows(iLoop).Item("Rate")) & ", " _
                        & " " & Val(dtMRPRef_JWO.Rows(iLoop).Item("NumVal1_Capacity")) & ", " _
                        & " " & Val(dtMRPRef_JWO.Rows(iLoop).Item("ComponentFormula")) & ", " _
                        & " " & Val(dtMRPRef_JWO.Rows(iLoop).Item("Consumption")) & ", " _
                        & " " & Val(dtMRPRef_JWO.Rows(iLoop).Item("ComponentValue")) & ", " _
                        & " " & Val(dtMRPRef_JWO.Rows(iLoop).Item("JWO_MRPRate")) & ", " _
                        & " " & Val(dtMRPRef_JWO.Rows(iLoop).Item("JWO_MRPCapacity")) & ", " _
                        & " '" & strMRPrefInput & "','" & strMRPrefOutput & "',1);" & vbNewLine

                End If
            Next


            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "MRPRef_SetIndex(MRPRef_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
#End Region

#Region " Client Side Script "

        Protected Function BuildClientSideScript_TaxCalcultion() As String
            Dim i As Integer
            Dim strSomeScript, sPaymentModeArray, sPaymentModeValidation As String
            Page.ClientScript.RegisterClientScriptInclude("VPOCalculation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/VPOCalculation.js")
            strSomeScript = "" : sPaymentModeValidation = "" : sPaymentModeArray = ""
            strSomeScript &= BuildClientSideScript_TermsAndConditions()
            If Not IsNothing(dt_PaymentMode) Then
                For i = 0 To dt_PaymentMode.Rows.Count - 1
                    If sPaymentModeArray <> "" Then sPaymentModeArray &= "|"
                    If sPaymentModeValidation <> "" Then sPaymentModeValidation &= "|"
                    sPaymentModeArray &= Trim(dt_PaymentMode.Rows(i).Item("Descr")) & "~"
                    sPaymentModeArray &= Trim(dt_PaymentMode.Rows(i).Item("ID"))
                    sPaymentModeValidation &= Trim(dt_PaymentMode.Rows(i).Item("Descr")) & "~"
                    sPaymentModeValidation &= Trim(dt_PaymentMode.Rows(i).Item("ID")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval1")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval2")) & "~"
                    sPaymentModeValidation &= Val(dt_PaymentMode.Rows(i).Item("Numval3")) & "~"
                Next
            End If

            '' ---------- Initiate JS ----------------------------------------------------------------------
            '' ---------------------------------------------------------------------------------------------
            'PayMentMode Bind
            'sPaymentModeArray = FrontObject.GetDataTableToString("Select Isnull(MainDescr,'') As Descr,pGenRowID As ID from GenMSt Where GenID='110' Order By Isnull(MainDescr,'') ")

            'strSomeScript = " FillComboStringByID('cboPaymentMode'," & sPaymentModeArray & ", 'hdPaymentModeID','-Select Payment Mode-'); " & vbNewLine
            ' --- Put Data --------------------------------------------------------------------------------- 

            strSomeScript &= "SetVPOCalculationVar('" & strVPOTypeID & "','" & strTaxesCalculation & "','" & sPaymentModeArray & "','" & sPaymentModeValidation & "');" & vbNewLine

            If IsNothing(dt_TaxCalculation) Then Return strSomeScript
            If dt_TaxCalculation.Rows.Count > 0 Then
                For i = 0 To dt_TaxCalculation.Rows.Count - 1
                    strSomeScript &= "Section_Add('" & strTaxesCalculation & "',5,1,0, " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("recEnable")) & ", " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("Row_ID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadID")) & "', " _
               & " '" & Trim(dt_TaxCalculation.Rows(i).Item("TaxHeadName")) & "', " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaType")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxFormulaValue")) & ", " _
               & " " & Val(dt_TaxCalculation.Rows(i).Item("TaxCalculateValue")) & " " _
               & " );" & vbNewLine
                Next
            End If

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            'strSomeScript &= "Material_01_SetIndex(Material_01_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Function BuildClientSideScript_TermsAndConditions() As String
            Dim i As Integer
            Dim strSomeScript, sPaymentModeArray, sPaymentModeValidation As String
            strSomeScript = "" : sPaymentModeValidation = "" : sPaymentModeArray = ""
            '' ---------------------------------------------------------------------------------------------

            strSomeScript = "TermACond_SetVar(" & IIf(btnSubmit.Visible, 0, 1) & ", " & CommonFxn.User.ScreenType & ");" & vbNewLine

            If IsNothing(dt_TermsAndConditions) Then Return strSomeScript

            If dt_TermsAndConditions.Rows.Count > 0 Then
                For i = 0 To dt_TermsAndConditions.Rows.Count - 1
                    strSomeScript &= "TermACond_AddNew('" & sTermsAndConditions & "'," _
                    & " '" & Trim(dt_TermsAndConditions.Rows(i).Item("Row_ID")) & "', " _
                    & " '" & Trim(dt_TermsAndConditions.Rows(i).Item("TermACond_ID")) & "', " _
                    & " " & Val(dt_TermsAndConditions.Rows(i).Item("SeqNo")) & ", " _
                    & " '" & FrontObject.FixJSText(Trim(dt_TermsAndConditions.Rows(i).Item("SName"))) & "', " _
                    & " '" & FrontObject.FixJSText(Trim(dt_TermsAndConditions.Rows(i).Item("Descripation"))) & "', " _
                    & " " & Val(dt_TermsAndConditions.Rows(i).Item("recEnable")) & " " _
                    & " );" & vbNewLine
                Next
            End If



            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/BuyerEaseBH.StyleEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")

            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VPOEntry', VPOEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Tab View Related Functions ----------------------------------            
            sbScript.Append("var isTabView = " & IIf(IsTabView = 1, "true", "false") & ";" & vbNewLine)

            sbScript.Append("SaveClassicViewSetting();" & vbNewLine)

            sbScript.Append(" HideAllTabs(); " & vbNewLine)
            If IsTabView Then sbScript.Append(" ResetTabs(GetValueByID('hdSelectedTab'));" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- MRP Ref -------------------------------------By Deepak
            If ("_31_36_").IndexOf(strVPOTypeID) > 0 Then
                sbScript.Append(BuildClientSideScript_MRPRef())
            End If
            '' ---- MRP Ref -------------------------------------By Deepak

            ''---- Add Material -------------------------------------By Deepak
            If strVPOTypeID = "01" Then
                sbScript.Append(BuildClientSideScript_01())
            ElseIf strVPOTypeID = "11" Then
                sbScript.Append(BuildClientSideScript_11())
            End If
            ''----Add Material  -------------------------------------By Deepak

            ''---- Tax Calculation -------------------------------------By Deepak
            If strVPOTypeID <> "36" Then
                sbScript.Append(BuildClientSideScript_TaxCalcultion())
            Else
                Page.ClientScript.RegisterClientScriptInclude("VPOCalculation", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/VPOCalculation.js")
            End If
            ''---- Tax Calculation -------------------------------------By Deepak


            ' ----- Send Mail ----------- By Mohit on 20 Mar 2015
            If blnShowSendMailDialog Then
                Page.ClientScript.RegisterClientScriptInclude("MRPSendMail", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/MRPRateSendMail.js")
            End If

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class

End Namespace
