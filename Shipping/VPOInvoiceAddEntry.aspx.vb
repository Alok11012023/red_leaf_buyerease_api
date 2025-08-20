Namespace BuyerEaseBH

    Partial Class VPOInvoiceAddEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public ds As DataSet
        Public IsVPOApprovalEnabled As Boolean
        Public strOptionID, strPOItemHdrID, strPOID, strPONo, strInvID, strAssoInvNo, strInvDt, strShipToID, strAssoType, strVPOCaptionMainID, strProcess_RowID, strProcessID As String
        Public intDtFormat, intPOTypeID, intSaveSuccess As Integer
        Public blnInvNoAutoGenerate As Boolean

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(VPOInvoiceAddEntry))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            strOptionID = Trim(Request("OptionID"))
            strPOItemHdrID = Trim(Request("POItemHdrID"))
            strVPOCaptionMainID = Trim(Request("VPOMainID")) 'Use For VPO Caption Type And Code Generation
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            blnInvNoAutoGenerate = Not CommonFxn.CodeGenerationLogic.IsFeedable("69")   '0 = NonFeedable AND 1 = Feedable

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            If Trim(Request("hdPORowID")) <> "" Then strPOID = Trim(Request("hdPORowID"))
            strInvDt = CommonFxn.DateCheck.DateToString(Now())
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            If CommonFxn.User.ContactType > 0 Then
                strAssoType = IIf(CommonFxn.User.ContactType = 2, "02", "01")
            End If
            If Not Page.IsPostBack Then
                If Not FillAssoType() Then Response.Redirect(CommonFxn.GErrorPage)
            End If
            ErrorCode2Msg()
            Me.Title = "Invoice Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Data Load "
#Region " Associate Type Fill in DDL "
        Private Function FillAssoType() As Boolean
            FrontObject = New FrontCommon(CommonFxn)
            Dim strQry As String
            strQry = " Select t.SubID,t.SubDescr from ( Select optionName as SubDescr,'01' SubID from optiontable where optionid ='302041000' union Select optionName as SubDescr,'11' SubID from optiontable where optionid = '302044000' " & _
                    " union Select optionName as SubDescr,'31' SubID from optiontable where optionid='302046000' union Select optionName as SubDescr,'36' SubID from optiontable where optionid ='302048000' )t  " & _
                    " Union " & _
                    " Select '0' SubID,'[Not Selected]' SubDescr " & _
                    " Union " & _
                    " Select '41' SubID,'Vendor PO' SubDescr " & _
                    " Order by SubID "

            'strQry = " Select SubID, SubDescr from Sysdata22 " & _
            '         " Where GenID = '31' And SubID IN ('16','17','18') " & _
            '         " Union " & _
            '         " Select '0' SubID,'[Not Selected]' SubDescr " & _
            '         " Union " & _
            '         " Select '1' SubID,'General' SubDescr " & _
            '         " Order by SubID "
            DataSet = CommonFxn.GetData(strQry)
            If DataSet Is Nothing Then Return False
            If DataSet.Tables(0).Rows.Count < 1 Then Return False

            FrontObject.FillDropDown(cboAssoType, DataSet.Tables(0))
            FrontObject.FindDropDown(cboAssoType, strAssoType)
            cboAssoType.Visible = (Trim(strAssoType) = "" Or cboAssoType.SelectedValue <> Trim(strAssoType)) And cboAssoType.Items.Count > 1
            Return True
        End Function
#End Region
#Region " Data Load Tables "
        Private Function LoadDataTables(Optional ByVal SetCombos As Boolean = False) As Boolean

            ' -- Check Rights ---------------------------------------------------------------
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            ' -------------------------------------------------------------------------------

            '' -- Load PO Details ------------------------------------------------------------
            'If Not Page.IsPostBack And Trim(strPOItemHdrID) <> "" Then
            '    strPOID = FrontObject.RetrieveInfo("POItemHdr", "pRowID = '" & Trim(strPOItemHdrID) & "'", "POID")
            'End If
            '' -------------------------------------------------------------------------------

            Return True
        End Function
#End Region
#End Region

#Region " Display Data "
#Region " Get Details of PO "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetInvoicePODetails(ByVal strPORef As String, ByVal strAssoType As String, Optional ByVal intCodeType As Int16 = 0) As String
            If Trim(strPORef) = "" Then Return ""

            Dim strQry, strValue As String
            Dim ds00 As DataSet

            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            ' -- Load PO Details ------------------------------------------------------
            If strAssoType = "01" Then
                strQry = " Select ISNULL(VPO.pRowID,'') As pRowID, ISNULL(VPO.VPOTypeID,'') As VPOTypeID, ISNULL(VPO.IIVPONo,'') As IIVPONo, ISNULL(VPO.VPODate,'') As VPODate, ISNULL(VPO.Status,'') As Status, " & _
                         " ISNULL(VPO.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As Party, ISNULL(VPO.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') As CompanyName " & _
                         " From VPOHdr VPO " & _
                         " INNER JOIN AssoHeader v on v.pRowID = VPO.VendorID " & _
                         " Inner JOIN AssoHeader co on co.pRowID = VPO.CompanyID " & _
                         " Where (VPO.pRowID = '" & Replace(strPORef, "'", "''") & "') "
                strQry &= " Order by VPO.recAddDt Desc, VPO.pRowID Desc "
            ElseIf strAssoType = "11" Then
                strQry = " Select VPO.PR_RowID As PR_RowID,VPO.VPOHDRID,VPO.VPODate,VPO.ProcessID,VPO.IIVPONo,VPO.VendorID,VPO.CompanyID,ISNULL(v.DisplayName,'') As Party,ISNULL(Co.DisplayName,'') As CompanyName," & _
                        " ISNULL(gmProc.MainDescr,'') As ProcessDescr,Isnull(Mat.ItemDescr,'') As Mat_Descr,Isnull(RMat.ItemDescr,'') As RMat_Descr,AcceptedQty From " & _
                        " ( Select VDTL.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.ItemID,VPO.IIVPONo, RM.RMaterialID,PR.ProcessID,PR.pRowID As PR_RowID," & _
                        " Sum(Isnull(CPDtl.AcceptedQty,0)) As AcceptedQty from VPOItemProcess PR Inner Join VPORawMaterial RM on RM.pRowID=PR.VPORawMatID " & _
                        " Inner Join VPOItemDtl VDTL on VDTL.pRowID=RM.VPOItemDtlID Inner Join VPOHDR VPO on VPO.pRowID=VDTL.VPOHDRID Inner Join " & _
                        " ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=VDTL.pRowID Where Isnull(VPO.ApprovalStatus,0)>0 " & _
                        " And VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End) " & _
                        " Group By VDTL.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.ItemID,VPO.IIVPONo,RM.RMaterialID,PR.ProcessID,PR.pRowID,Isnull(PR.ShippedQty,0) " & _
                        " Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(PR.ShippedQty,0))>0) As  VPO INNER JOIN AssoHeader v on v.pRowID = VPO.VendorID Inner JOIN AssoHeader " & _
                        " co on co.pRowID = VPO.CompanyID Inner Join GenMst gmProc On gmProc.pGenRowID = VPO.ProcessID And GenID = '045' And numVal3 = 8" & _
                        " Left Join  vWMaterialMst Mat on Mat.pRowID = VPO.ItemID Left Join  vWMaterialMst RMat on RMat.pRowID = VPO.RMaterialID " & _
                        " Where (VPO.PR_RowID = '" & Replace(strPORef, "'", "''") & "') "
            ElseIf strAssoType = "31" Or strAssoType = "36" Then
                strQry = " Select Distinct VPO.VPOHdrID,VPO.IIVPONO,VPO.VPODate,VPO.PActivityID,VPO.MRPRefID As ReturnValues,VPO.MRPNO,Isnull(Activity.MainDescr,'') As PActivityDS,VPO.VendorID,VPO.CompanyID, " & _
                         " (Case When VPOTypeID='36' Then Isnull(Ven36.MainDescr,'') Else ISNULL(v.DisplayName,'') End) As Party,ISNULL(Co.DisplayName,'') As CompanyName from ( " & _
                         " Select VPO.pRowID As VPOHdrID,Isnull(VPO.IIVPONO,'') As IIVPONO,VPO.VPOTypeID,VPO.VendorID,VPO.CompanyID,VPO.VPODate,Isnull(VPO.PActivity,'') As PActivityID, " & _
                         " Ref.pRowID As MRPRefID,CS.POMRPHdrID As MRPNO,VOut.pRowID,VOut.MaterialID,Isnull(VOut.Qty,0) As OrderQty,CHdr.TrxType, " & _
                         " Isnull(VOut.ShippedQty,0)  As ShippedQty,Sum(Isnull(CPDTL.AcceptedQty,0)) As AcceptedQty from VPOHdr VPO  " & _
                         " Inner Join VPOMRPRef Ref on Isnull(Ref.VPOHdrID,'')=VPO.pRowID Inner Join VPOOutputMaterialDtl VOut on Isnull(VOut.VPOMRPRefID,'')=Ref.pRowID " & _
                         " Inner Join POMRPCostSheet CS on CS.pRowID=Ref.MRPCostSheetID Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VOut.pRowID  " & _
                         " Inner Join  ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
                         " Where CHdr.Status='70' And CHdr.TrxType=" & IIf(strAssoType = "31", "14", "31") & " And Isnull(ApprovalStatus,0)>0 And VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End)  " & _
                         " Group By VPO.pRowID,Isnull(VPO.IIVPONO,''),VPO.VPOTypeID,VPO.VendorID,VPO.CompanyID,VPO.VPODate,VPO.PActivity,Ref.pRowID,CS.POMRPHdrID,VOut.pRowID, " & _
                         " VOut.MaterialID,VOut.Qty,Isnull(VOut.ShippedQty,0),CHdr.TrxType Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(VOut.ShippedQty,0))>0  " & _
                         " ) As VPO  " & _
                         " Left Join GenMst Activity On Activity.pGenRowID = Isnull(VPO.PActivityID,'') And Activity.numVal3=3 And Activity.GenID='045' Inner JOIN AssoHeader co on  " & _
                         " co.pRowID = VPO.CompanyID  Left JOIN AssoHeader v on v.pRowID = VPO.VendorID  Left JOIN GenMst Ven36 On Ven36.pGenRowID = VPO.VendorID And Ven36.GenID='445'  " & _
                         " And Ven36.numVal3=1  " & _
                         " Where 1=1 And MRPRefID='" & Replace(strPORef, "'", "''") & "'"
            End If

            ds00 = CommonFxn.GetData(strQry)
            If ds00.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------
            strValue = ""
            ' -- Build Return Values --------------------------------------------------

            ' VPO ID
            If strAssoType = "01" Then
                strValue = Trim(ds00.Tables(0).Rows(0).Item("pRowID"))
            ElseIf strAssoType = "11" Then
                strValue = Trim(ds00.Tables(0).Rows(0).Item("VPOHDRID"))
            Else
                strValue = Trim(ds00.Tables(0).Rows(0).Item("VPOHDRID"))
            End If

            ' check rules and policies for status
            'If Val(ds00.Tables(0).Rows(0).Item("VPOTypeID")) = "01" Then
            '    IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~32~08")) > 0
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("VPOTypeID")) = "11" Then
            '    IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~34~08")) > 0
            'Else
            '    IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~36~08")) > 0
            'End If

            '' Error Message
            'If Val(ds00.Tables(0).Rows(0).Item("Status")) = "20" AndAlso IsVPOApprovalEnabled = False Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & ""
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = "20" AndAlso IsVPOApprovalEnabled = True Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & "The purchase order is not Approved. Cannot Raise Invoice."
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = "70" AndAlso IsVPOApprovalEnabled = True Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & ""
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = "70" AndAlso IsVPOApprovalEnabled = False Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & "The purchase order is not Approved. Cannot Raise Invoice."
            'Else
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & "The purchase order is "
            '    If Val(ds00.Tables(0).Rows(0).Item("Status")) = 50 Then
            '        strValue &= "Cancelled"
            '    ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = 65 Then
            '        strValue &= "Closed"
            '    Else : strValue &= "On Hold"
            '    End If
            '    strValue &= ". Cannot Raise Invoice."
            'End If

            ' PO Type
            'strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("VPOTypeID")) _
            '    & Chr(252) & POFxn.GetPOTypeDescr("", Trim(ds00.Tables(0).Rows(0).Item("VPOTypeID")))

            ' VPO No. & VPO Order Date
            strValue &= Chr(252) & "VPO No." _
               & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("IIVPONo")) _
               & Chr(252) & "VPO Date " _
               & Chr(252) & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("VPODate"), intDtFormat, True)

            ' Company
            strValue &= Chr(252) & "Company" & Chr(252) _
                & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("CompanyID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                & Trim(ds00.Tables(0).Rows(0).Item("CompanyName")) & "</a>"

            ' Vendor
            strValue &= Chr(252) & "Associate" & Chr(252) _
                & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("VendorID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                & Trim(ds00.Tables(0).Rows(0).Item("Party")) & "</a>"

            If strAssoType = "11" Then
                'Process Name
                strValue &= Chr(252) & "Process Name" _
               & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("ProcessDescr"))

                strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("PR_RowID")) _
               & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("ProcessID"))
            End If

            If strAssoType = "31" Or strAssoType = "36" Then
                'Production Activity
                strValue &= Chr(252) & "Production Activity" _
               & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("PActivityDS"))

                strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("ReturnValues")) _
               & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("PActivityID"))
            End If

            Return strValue
        End Function
#End Region
#Region " Get Details of Challan "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetInvoiceChallanDetails(ByVal strPORef As String, Optional ByVal intCodeType As Int16 = 0) As String
            If Trim(strPORef) = "" Then Return ""

            Dim strQry, strValue As String
            Dim ds00 As DataSet

            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            ' -- Load PO Details ------------------------------------------------------
            strQry = " Select ISNULL(CHdr.pRowID,'') As pRowID, ISNULL(CHdr.ChallanNo,'') As ChallanNo, ISNULL(CHdr.TrxType,'') As TrxType, ISNULL(CHdr.StoreID,'') As StoreID, " & _
                     " ISNULL(gdStore.MainDescr,'') As StoreName, ISNULL(CHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, ISNULL(CHdr.ToStoreID,'') As ToStoreID, " & _
                     " ISNULL(gdStore2.MainDescr,'') As ToStoreName, CHdr.StockDt, ISNULL(Co.DisplayName,'') As CompanyName, ISNULL(CHdr.CompanyID,'') As CompanyID" & _
                     " From ChallanHdr CHdr " & _
                     " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
                     " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                     " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
                     " Left JOIN AssoHeader co on co.pRowID = CHdr.CompanyID " & _
                     " Where (CHdr.pRowID = '" & Replace(strPORef, "'", "''") & "') "
            strQry &= " Order by CHdr.recAddDt Desc, CHdr.pRowID Desc "
            ds00 = CommonFxn.GetData(strQry)
            If ds00.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------

            ' -- Build Return Values --------------------------------------------------

            ' VPO ID
            strValue = Trim(ds00.Tables(0).Rows(0).Item("pRowID"))

            '' check rules and policies for status
            'If Val(ds00.Tables(0).Rows(0).Item("VPOTypeID")) = "01" Then
            '    IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~32~08")) > 0
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("VPOTypeID")) = "11" Then
            '    IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~34~08")) > 0
            'Else
            '    IsVPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~36~08")) > 0
            'End If

            '' Error Message
            'If Val(ds00.Tables(0).Rows(0).Item("Status")) = "20" AndAlso IsVPOApprovalEnabled = False Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & ""
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = "20" AndAlso IsVPOApprovalEnabled = True Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & "The purchase order is not Approved. Cannot Raise Invoice."
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = "70" AndAlso IsVPOApprovalEnabled = True Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & ""
            'ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = "70" AndAlso IsVPOApprovalEnabled = False Then
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & "The purchase order is not Approved. Cannot Raise Invoice."
            'Else
            '    strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Status")) _
            '        & Chr(252) & "The purchase order is "
            '    If Val(ds00.Tables(0).Rows(0).Item("Status")) = 50 Then
            '        strValue &= "Cancelled"
            '    ElseIf Val(ds00.Tables(0).Rows(0).Item("Status")) = 65 Then
            '        strValue &= "Closed"
            '    Else : strValue &= "On Hold"
            '    End If
            '    strValue &= ". Cannot Raise Invoice."
            'End If

            ' PO Type
            'strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("VPOTypeID")) _
            '    & Chr(252) & POFxn.GetPOTypeDescr("", Trim(ds00.Tables(0).Rows(0).Item("VPOTypeID")))

            ' VPO No. & VPO Order Date
            strValue &= Chr(252) & "Challan No." _
               & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("ChallanNo")) _
               & Chr(252) & "Stock Date " _
               & Chr(252) & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("StockDt"), intDtFormat, True)

            ' Company
            strValue &= Chr(252) & "Company" & Chr(252) _
                & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("CompanyID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                & Trim(ds00.Tables(0).Rows(0).Item("CompanyName")) & "</a>"

            ' Vendor
            strValue &= Chr(252) & "Store Name" & Chr(252) _
                & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("StoreID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                & Trim(ds00.Tables(0).Rows(0).Item("StoreName")) & "</a>"

            Return strValue
        End Function
#End Region
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strQry As String
            Dim dtPO As DataTable

            ' ============== Get Values ============================================================================
            ' -- Get Form Values to Datatables ----------------------------------------------
            strInvID = ""
            strAssoType = Trim(hdAssoTypeID.Value)
            strPOID = Trim(Request("hdPOListID"))
            strPONo = Trim(Request("txtPOListID"))
            strAssoInvNo = Trim(Request("txtAssoInvNo"))
            strInvDt = Trim(Request("txtInvDate"))

            strProcessID = Trim(Request("hdPOPrcoessID"))
            strProcess_RowID = Trim(Request("hdPOPrcoess_RowID"))

            If strAssoType = "41" Then
                dtPO = GetChallanHeader()
            Else
                dtPO = GetPOHeader()
            End If
            If dtPO.Rows.Count < 1 Then
                ErrorCode2Msg("Incorrect.. does not exist!")
                Exit Sub
            End If

            
            ' -- Server side Validation -----------------------------------------------------
            If CommonFxn.CodeGenerationLogic.IsFeedable("69") Then
                strQry = " Select pRowID From VPOInvoiceHdr " & _
                    " Where VendorInvoiceNo = '" & Replace(strAssoInvNo, "'", "''") & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Duplicate Invoice No. " & strAssoInvNo & "!")
                    Exit Sub
                End If
            End If
            ' -------------------------------------------------------------------------------
            ' ======================================================================================================

            ' ============== Save Values ===========================================================================
            ' -- Save Invoice ---------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If

            strInvID = CommonFxn.GenerateNewID("VPOInvoiceHdr")
            If Trim(strAssoInvNo) = "" Then strAssoInvNo = FrontObject.removeZeros(strInvID, 3)
            strQry = " Insert into VPOInvoiceHdr ( pRowID, LocID, OrderType, InvoiceNo, VendorInvoiceNo, InvoiceDate, " & _
                " VendorID, CompanyID, TempInvoiceNo, " & _
                " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt, Status,ProcessID) " & _
                " Values ('" & strInvID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strAssoType & "', " & _
                " '', " & _
                " '" & Replace(Trim(strAssoInvNo), "'", "''") & "', " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(strInvDt, 0) & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("VendorID")) = "", "Null", "'" & dtPO.Rows(0).Item("VendorID") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtPO.Rows(0).Item("CompanyID") & "'") & ", " & _
                " '" & FrontObject.removeZeros(strInvID, 3) & "', " & _
                " 1, 1, '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getDate(), " & _
                " '00' ,'" & strProcessID & "') "
            If CommonFxn.ExecuteQuery(strQry, strInvID, "Insertion", "VPOInvoiceHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Invoice Header!!")
                strInvID = ""
                Exit Sub
            End If

            ' Generate Invoice No Auto Genearted through company and vendor(Supplier, Jobworker, Processor And Production Unit)
            If blnInvNoAutoGenerate Then
                If Not CommonFxn.CodeGenerationLogic.GenerateNumber("69", strInvID) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~69~69")) & "!!")
                    Exit Sub
                End If
            End If

            ' -- Save Item Details ----------------------------------------------------------
            If Not GetAndInsertVPOItems() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            ' ======================================================================================================

            intSaveSuccess = 1
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Private Function GetPOHeader() As DataTable
            Dim strQry As String

            ' ------ Get PO Values ----------------------------------------------------------
            strQry = " Select ISNULL(VPO.pRowID,'') As pRowID, ISNULL(VPO.VPOTypeID,'') As VPOTypeID, ISNULL(VPO.IIVPONo,'') As IIVPONo, ISNULL(VPO.VPODate,'') As VPODate, ISNULL(VPO.Status,'') As Status, " & _
                     " ISNULL(VPO.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As VendorName, ISNULL(VPO.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') As CompanyName " & _
                     " From VPOHdr VPO " & _
                     " INNER JOIN AssoHeader v on v.pRowID = VPO.VendorID " & _
                     " Inner JOIN AssoHeader co on co.pRowID = VPO.CompanyID " & _
                     " Where VPO.pRowID = '" & Trim(strPOID) & "' "
            ds = CommonFxn.GetData(strQry)
            ' -------------------------------------------------------------------------------
            Return ds.Tables(0)
        End Function

        Private Function GetChallanHeader() As DataTable
            Dim strQry As String

            ' ------ Get PO Values ----------------------------------------------------------
            strQry = " Select ISNULL(CHdr.pRowID,'') As pRowID, ISNULL(CHdr.ChallanNo,'') As ChallanNo, ISNULL(CHdr.TrxType,'') As TrxType, ISNULL(CHdr.StoreID,'') As StoreID, " & _
                     " ISNULL(gdStore.MainDescr,'') As StoreName, ISNULL(CHdr.VendorID,'') As VendorID, ISNULL(gdVendor.DisplayName,'') As VendorName, ISNULL(CHdr.ToStoreID,'') As ToStoreID, " & _
                     " ISNULL(gdStore2.MainDescr,'') As ToStoreName, CHdr.StockDt, ISNULL(Co.DisplayName,'') As CompanyName, ISNULL(CHdr.CompanyID,'') As CompanyID" & _
                     " From ChallanHdr CHdr " & _
                     " Inner Join GenMst gdStore on gdStore.pGenRowID = cHdr.StoreID " & _
                     " Left Join Assoheader gdVendor on gdVendor.pRowID = cHdr.VendorID " & _
                     " Left Join GenMst gdStore2 on gdStore2.pGenRowID = cHdr.ToStoreID " & _
                     " Left JOIN AssoHeader co on co.pRowID = CHdr.CompanyID " & _
                     " Where CHdr.pRowID = '" & Trim(strPOID) & "' "
            ds = CommonFxn.GetData(strQry)
            ' -------------------------------------------------------------------------------
            Return ds.Tables(0)
        End Function

        Private Function GetAndInsertVPOItems() As Boolean
            Dim strQry, strpNewRowID, strPActivityID As String
            Dim dtPODtl As DataTable
            strPActivityID = "" : strQry = ""
            ' ============== Load PO Item Details ==================================================================
            '------------Load PO Item details----------------------------
            If strAssoType = "01" Then
                strQry = " Select VPOItemDtlID,VPOHdrID,ItemID,ItemPrice,OrderQty,ISNULL(ShippedQty,0) As ShippedQty,ISNULL(AcceptedQty,0) As ActualReceived,(ISNULL(AcceptedQty,0)-ISNULL(ShippedQty,0)) As AcceptedQty, ChallanHdrID from ( " & _
                        " Select ISNULL(VIDtl.pRowID,'') As VPOItemDtlID, ISNULL(VIDtl.VPOHdrID,'') As VPOHdrID,ISNULL(VIDtl.ItemID,'') As ItemID,ISNULL(VIDtl.ShippedQty,0) As ShippedQty_Old, " & _
                        " ISNULL(VIDtl.ItemPrice,'') As ItemPrice,VPO.Status,Isnull(VPO.ApprovalStatus,0) As ApprovalStatus,ISNULL(VIDtl.OrderQty,0) As OrderQty,Sum(ISNULL((CPODtl.AcceptedQty),0)) As AcceptedQty, " & _
                        " CHdr.pRowID As ChallanHdrID, " & _
                        " TotalAcceptedQty = ISNULL((Select Sum(Isnull(CPDtl1.AcceptedQty,0)) From ChallanPODtl CPDTL1 " & _
                        "                          Inner Join ChallanDtl CDtl1 on CDtl1.pRowID=CPDtl1.ChallanDtlID " & _
                        "                          Inner Join Challanhdr CHdr1 on CHdr1.pRowID=CDtl1.ChallanhdrID" & _
                        "                          Where CPDTL1.VPOItemDtlID = ISNULL(VIDtl.pRowID,'') And CHdr1.Status='70' And CHdr1.TrxType='11'),0), " & _
                        " ShippedQty = ISNULL((Select Sum(ISNULL(InvoiceQty,0)) As InvoicQty From VPOInvoicePODtl Where ChallanHdrID = CHdr.pRowID And VPOItemDtlID = ISNULL(VIDtl.pRowID,'')),0)" & _
                        " From VPOHdr VPO " & _
                        " Inner Join VPOItemDtl VIDtl On VIDtl.VPOHdrID = VPO.pRowID " & _
                        " Inner Join ChallanPODtl CPODtl On CPODtl.VPOItemDtlID = VIDtl.pRowID " & _
                        " Inner Join ChallanDtl CDtl On CDtl.pRowID = CPODtl.ChallanDtlID " & _
                        " Inner Join ChallanHdr CHdr On CHdr.pRowID = CDtl.ChallanHdrID " & _
                        " Where 1=1 And CHdr.Status='70' And CHdr.TrxType='11' And VPO.pRowID = '" & strPOID & "' " & _
                        " And CHdr.pRowID not in (Select ChallanHdrID From VPOInvoicePODtl Where (ChallanHdrID = CHdr.pRowID And VPOItemDtlID = ISNULL(VIDtl.pRowID,'') And InvoiceQty >= Isnull(CPODtl.AcceptedQty,0))) " & _
                        " Group By ISNULL(VIDtl.pRowID,''),CHdr.pRowID,ISNULL(VIDtl.VPOHdrID,''),ISNULL(VIDtl.ItemID,''),ISNULL(VIDtl.ShippedQty,0),ISNULL(VIDtl.ItemPrice,''),VPO.Status,Isnull(VPO.ApprovalStatus,0),ISNULL(VIDtl.OrderQty,0) " & _
                        " ) As T /*Where (ISNULL((AcceptedQty),0)-ISNULL((ShippedQty),0)) > 0*/   Where T.TotalAcceptedQty - ShippedQty_Old > 0"

            ElseIf strAssoType = "11" Then
                strQry = " Select VPO.PR_RowID,VPO.ProcessID,PR_Rate As ItemPrice,VDTL_RowID As VPOItemDtlID,OrderQty,ShippedQty,VPO.VPOHdrID,VPO.VPODate,VPO.ItemID,VPO.IIVPONo, ISNULL(gmProc.MainDescr,'') As ProcessDescr,(AcceptedQty - ShippedQty) As AcceptedQty, ChallanHdrID From (" & _
                        " Select VDTL.VPOHDRID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.pRowID As VDTL_RowID,Isnull(VDTL.OrderQty,0) As OrderQty,Isnull(PR.ShippedQty,0) As ShippedQty_Old,VDTL.ItemID,VPO.IIVPONo," & _
                        " RM.RMaterialID,PR.ProcessID,PR.pRowID As PR_RowID,Isnull(PR.Rate,0) As PR_Rate,Sum(Isnull(CPDtl.AcceptedQty,0)) As AcceptedQty, " & _
                        " CHdr.pRowID As ChallanHdrID, " & _
                        " TotalAcceptedQty = ISNULL((Select Sum(Isnull(CPDtl1.AcceptedQty,0)) From ChallanPODtl CPDTL1 " & _
                        "                          Inner Join ChallanDtl CDtl1 on CDtl1.pRowID=CPDtl1.ChallanDtlID " & _
                        "                          Inner Join Challanhdr CHdr1 on CHdr1.pRowID=CDtl1.ChallanhdrID" & _
                        "                          Where CPDTL1.VPOItemDtlID = VDTL.pRowID And CHdr1.Status='70' And CHdr1.TrxType='13'),0), " & _
                        " ShippedQty = ISNULL((Select Sum(ISNULL(InvoiceQty,0)) As InvoicQty From VPOInvoicePODtl Where ChallanHdrID = CHdr.pRowID And VPOItemProcessID = PR.pRowID),0) " & _
                        " from VPOItemProcess PR " & _
                        " Inner Join VPORawMaterial RM on RM.pRowID=PR.VPORawMatID " & _
                        " Inner Join VPOItemDtl VDTL on VDTL.pRowID=RM.VPOItemDtlID " & _
                        " Inner Join VPOHDR VPO on VPO.pRowID=VDTL.VPOHDRID " & _
                        " Inner Join  ChallanPODtl CPDtl on Isnull(CPDtl.VPOItemDtlID,'')=VDTL.pRowID " & _
                        " Inner Join  ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID  " & _
                        " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
                        " Where  CHdr.Status='70' And CHdr.TrxType='13' And Isnull(VPO.ApprovalStatus,0)>0 And VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End) And PR.pRowID = '" & strProcess_RowID & "' " & _
                        " And CHdr.pRowID not in (Select ChallanHdrID From VPOInvoicePODtl Where (ChallanHdrID = CHdr.pRowID And VPOItemProcessID = PR.pRowID And InvoiceQty >= Isnull(CPDtl.AcceptedQty,0))) " & _
                        " Group By VDTL.VPOHDRID,CHdr.pRowID,VPO.VPODate,VPO.VendorID,VPO.CompanyID,VDTL.pRowID,Isnull(VDTL.OrderQty,0),Isnull(PR.ShippedQty,0),VDTL.ItemID,VPO.IIVPONo, " & _
                        " RM.RMaterialID,PR.ProcessID,PR.pRowID,PR.Rate,Isnull(VDTL.ShippedQty,0)  " & _
                        " /*Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(PR.ShippedQty,0))>0*/) As  VPO " & _
                        " Inner Join GenMst gmProc On gmProc.pGenRowID = VPO.ProcessID And GenID = '045' And numVal3 = 8  " & _
                        " Where VPO.TotalAcceptedQty - VPO.ShippedQty_Old > 0 Order By PR_RowID"
            ElseIf strAssoType = "31" Or strAssoType = "36" Then
                strQry = " Select Inv.* From ( " & _
                    " Select VPO.pRowID As VPOHdrID,Isnull(VPO.IIVPONO,'') As IIVPONO,VPO.VPOTypeID,VPO.VendorID,VPO.CompanyID,VPO.VPODate,Isnull(VPO.PActivity,'') As PActivityID, " & _
                    " CS.POMRPHdrID As MRPNO,Ref.pRowID As VPOItemDtlID,VOut.pRowID As PR_RowID ,VOut.MaterialID As ItemID,Isnull(VOut.Qty,0) As OrderQty,CHdr.TrxType,Isnull(VOut.ShippedQty,0) As ShippedQty,Isnull(Ref.Rate,0) As ItemPrice, " & _
                    " Sum(Isnull(CPDTL.AcceptedQty,0)) As AcceptedQty_Old, " & _
                    " TotalAcceptedQty = ISNULL((Select Sum(Isnull(CPDtl1.AcceptedQty,0)) From ChallanPODtl CPDTL1 " & _
                    "                          Inner Join ChallanDtl CDtl1 on CDtl1.pRowID=CPDtl1.ChallanDtlID " & _
                    "                          Inner Join Challanhdr CHdr1 on CHdr1.pRowID=CDtl1.ChallanhdrID " & _
                    "                          Where CPDTL1.VPOInputItemDtlID = VOut.pRowID And CHdr1.Status='70' And CHdr1.TrxType='" & IIf(strAssoType = "31", "14", "31") & "' ),0), " & _
                    " CHdr.pRowID As ChallanHdrID, " & _
                    " AcceptedQty = Sum(Isnull(CPDTL.AcceptedQty,0)) - ISNULL((Select Sum(ISNULL(InvoiceQty,0)) As InvoicQty From VPOInvoicePODtl Where ChallanHdrID = CHdr.pRowID And VPOItemProcessID = VOut.pRowID),0) " & _
                    " from VPOHdr VPO  " & _
                    " Inner Join VPOMRPRef Ref on Isnull(Ref.VPOHdrID,'')=VPO.pRowID " & _
                    " Inner Join VPOOutputMaterialDtl VOut on Isnull(VOut.VPOMRPRefID,'')=Ref.pRowID " & _
                    " Inner Join POMRPCostSheet CS on CS.pRowID=Ref.MRPCostSheetID " & _
                    " Inner Join ChallanPODtl CPDTL on Isnull(CPDTL.VPOInputItemDtlID,'')=VOut.pRowID " & _
                    " Inner Join  ChallanDtl CDtl on CDtl.pRowID=CPDtl.ChallanDtlID  " & _
                    " Inner Join Challanhdr CHdr on CHdr.pRowID=CDtl.ChallanhdrID  " & _
                    " Where CHdr.Status='70' And CHdr.TrxType='" & IIf(strAssoType = "31", "14", "31") & "' And Isnull(ApprovalStatus,0)>0 And VPO.Status=(Case When Isnull(ApprovalStatus,0)=1 Then '20' Else '70' End) And Ref.pRowID='" & strProcess_RowID & "' And VPO.VPOTypeID='" & strAssoType & "' And Ref.recEnable=1  " & _
                    " And CHdr.pRowID not in (Select ChallanHdrID From VPOInvoicePODtl Where (ChallanHdrID = CHdr.pRowID And VPOItemProcessID = VOut.pRowID And InvoiceQty >= Isnull(CPDTL.AcceptedQty,0))) " & _
                    " Group By VPO.pRowID,CHdr.pRowID,Isnull(VPO.IIVPONO,''),VPO.VPOTypeID,VPO.VendorID,VPO.CompanyID,VPO.VPODate,VPO.PActivity,CS.POMRPHdrID,Ref.pRowID, " & _
                    " VOut.pRowID,VOut.MaterialID,VOut.Qty,Isnull(VOut.ShippedQty,0),CHdr.TrxType,Isnull(Ref.Rate,0) " & _
                    " /*Having (Sum(Isnull(CPDtl.AcceptedQty,0))-Isnull(VOut.ShippedQty,0))>0*/  " & _
                    " ) Inv Where Inv.TotalAcceptedQty - Inv.ShippedQty > 0"
            ElseIf strAssoType = "41" Then
                strQry = " Select ISNULL(CDtl.pRowID,'') As VPOItemDtlID, ISNULL(CDtl.ChallanHdrID,'') As VPOHdrID, ISNULL(CDtl.ItemID,'') As ItemID, IsNull(CDtl.AcceptedQty,0) As OrderQty,IsNull(CDtl.AcceptedQty,0) As AcceptedQty, " & _
                        " ISNULL(CDtl.Rate,'') As ItemPrice, CHdr.pRowID As ChallanHdrID " & _
                        " From ChallanHdr CHdr Inner Join ChallanDtl CDtl On CDtl.ChallanHdrID = CHdr. pRowID " & _
                        " Where CHdr.pRowID = '" & strPOID & "' " & _
                        " Order By CDtl.pRowID "

            End If
            ds = CommonFxn.GetData(strQry)
            dtPODtl = ds.Tables(0)
            If dtPODtl.Rows.Count < 1 Then
                'ErrorCode2Msg("The purchase order has no balance quantity to ship.")
                Return False
            End If
            ' --------------------------------------------------------
            ' ======================================================================================================

            ' --- Build PO Item String -------------------------------
            Dim intI As Integer
            For intI = 0 To dtPODtl.Rows.Count - 1
                If strAssoType = "31" Or strAssoType = "36" Then
                    strPActivityID = Trim(dtPODtl.Rows(intI).Item("PR_RowID"))
                Else
                    strPActivityID = strProcess_RowID
                End If
                strpNewRowID = CommonFxn.GenerateNewID("VPOInvoicePODtl")
                strQry = " Insert into VPOInvoicePODtl (pRowID, LocID, InvoiceHdrID, VPOItemDtlID, " & _
                    " VPOHdrID, ItemID, OrderQty, ItemPrice,InvoicePrice,InvoiceQty, ReceivedQty, " & _
                    " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt, VPOItemProcessID, ChallanHdrID) " & _
                    " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strInvID & "', '" & Trim(dtPODtl.Rows(intI).Item("VPOItemDtlID")) & "', " & _
                    " '" & Trim(dtPODtl.Rows(intI).Item("VPOHdrID")) & "', '" & Trim(dtPODtl.Rows(intI).Item("ItemID")) & "'," & _
                    " '" & Trim(dtPODtl.Rows(intI).Item("OrderQty")) & "', " & Val(dtPODtl.Rows(intI).Item("ItemPrice")) & "," & Val(dtPODtl.Rows(intI).Item("ItemPrice")) & "," & Val(dtPODtl.Rows(intI).Item("AcceptedQty")) & "," & _
                    " " & Val(dtPODtl.Rows(intI).Item("AcceptedQty")) & ", " & _
                    " 1, 1, '" & CommonFxn.User.ID & "', getdate(), '" & CommonFxn.User.ID & "', getDate(), '" & strPActivityID & "', " & _
                    " '" & Trim(dtPODtl.Rows(intI).Item("ChallanHdrID")) & "'" & _
                    " ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not update Item details")
                    Return False
                End If

                'Update Shipped Qty in VPOItemDtl
                If ("_01_11_31_36_").IndexOf(strAssoType) > 0 Then
                    If Not SetShippedVPOQty(Trim(dtPODtl.Rows(intI).Item("VPOItemDtlID")), Trim(strAssoType), strPActivityID) Then
                        ErrorCode2Msg("Could not update Shipped Qty Details")
                        Return False
                    End If
                End If
                'Update Shipped Qty in VPOItemDtl

            Next
            ' --------------------------------------------------------
            Return True
        End Function

        Private Function SetShippedVPOQty(ByVal sVPOItemID As String, ByVal sOrderType As String, Optional ByVal sProcess_ID As String = "") As Boolean
            Dim sQuery As String = ""
            If sOrderType = "01" Then
                sQuery = "Update VPOItemDtl Set ShippedQty= "
                sQuery &= "("
                sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
                sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
                sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "' "
                sQuery &= ") "
                sQuery &= "Where pRowID='" & Trim(sVPOItemID) & "'"
            ElseIf sOrderType = "11" Then
                sQuery = "Update VPOItemProcess Set ShippedQty= "
                sQuery &= "("
                sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
                sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
                sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "'  And Isnull(Dtl.VPOItemProcessID,'')='" & sProcess_ID & "' "
                sQuery &= ") "
                sQuery &= "Where pRowID='" & Trim(sProcess_ID) & "' And VPOItemDTLID='" & Trim(sVPOItemID) & "' "
            Else
                sQuery = "Update VPOOutputMaterialDtl Set ShippedQty= "
                sQuery &= "("
                sQuery &= "Select Sum(Isnull(InvoiceQty,0)) from VPOInvoicePODtl Dtl "
                sQuery &= "Inner Join VPOInvoiceHdr Hdr on Hdr.pRowID=Dtl.InvoiceHdrID "
                sQuery &= "Where Dtl.recEnable=1 And Hdr.recEnable=1 And Hdr.OrderType='" & sOrderType & "' And Isnull(Dtl.VPOItemDTLID,'')='" & sVPOItemID & "' And Isnull(Dtl.VPOItemProcessID,'')='" & sProcess_ID & "' "
                sQuery &= ") "
                sQuery &= "Where pRowID='" & Trim(sProcess_ID) & "' And VPOMRPRefID='" & Trim(sVPOItemID) & "' "
            End If
            If CommonFxn.ExecuteQuery(sQuery, sVPOItemID, "Updation", "VPOItemDtl") < 0 Then
                Return False
            End If
            Return True
        End Function
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.VPOInvoiceAddEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------


            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VPOINVOICEADDENTRY', VPOInvoiceAddEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            


            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

        Protected Sub cboAssoType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboAssoType.SelectedIndexChanged
            hdAssoTypeID.Value = cboAssoType.SelectedValue
        End Sub
    End Class

End Namespace
