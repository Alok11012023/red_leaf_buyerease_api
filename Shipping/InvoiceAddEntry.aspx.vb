Namespace BuyerEaseBH

    Partial Class InvoiceAddEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public ds As DataSet
        Public strOptionID, strPOItemHdrID, strPOID, strPONo, strInvID, strInvNo, strInvDt, strShipToID, strInvoiceNoCaption As String
        Public intDtFormat, intPOTypeID, intSaveSuccess, blnAssoInv As Integer
        Public blnPrePack, blnPOAdvanceApplicable As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(InvoiceAddEntry))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOItemHdrID = Trim(Request("POItemHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            strInvoiceNoCaption = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~71~71"))

            ' blnPrePack added by mohit on 27 Apr 2015 for (Montrose Customization)
            blnPrePack = CommonFxn.GetOption("301015060")
            blnAssoInv = CommonFxn.GetOption("301036000")
            blnPOAdvanceApplicable = CommonFxn.GetOption("301023000")
            If Trim(Request("hdPORowID")) <> "" Then strPOID = Trim(Request("hdPORowID"))
            strInvDt = CommonFxn.DateCheck.DateToString(Now())
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()
            Me.Title = "Invoice Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables(Optional ByVal SetCombos As Boolean = False) As Boolean

            ' -- Check Rights ---------------------------------------------------------------
            If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            ' -------------------------------------------------------------------------------

            ' -- Load PO Details ------------------------------------------------------------
            If Not Page.IsPostBack And Trim(strPOItemHdrID) <> "" Then
                strPOID = FrontObject.RetrieveInfo("POItemHdr", "pRowID = '" & Trim(strPOItemHdrID) & "'", "POID")
            End If
            ' -------------------------------------------------------------------------------

            '' -- Initalize DataTable --------------------------------------------------------
            'strQry = " Select POHdr.pRowID As POID, POHdr.POType, " & _
            '    " POHdr.IIPONo, POHdr.ReciptDate, POHdr.BuyerPONo, POHdr.BuyerPODt, " & _
            '    " ISNULL(c.DisplayName,'') As Customer, ISNULL(Dept.MainDescr,'') as Department, " & _
            '    " ISNULL(v.DisplayName,'') As Vendor, ISNULL(Co.DisplayName,'') As CompanyName " & _
            '    " ISNULL(Team.TeamDescr,'') as Team, ISNULL(umMR.UserName,'') as MR, ISNULL(umMR.UserName,'') as LR "
            'If CommonFxn.User.ContactType = 1 Then      ' Customer
            '    strQry &= " (Case ISNULL(POHdr.CustomerID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
            'ElseIf CommonFxn.User.ContactType = 2 Then  ' Vendor
            '    strQry &= " (Case ISNULL(POHdr.VendorID,'') When '" & CommonFxn.User.ContactID & "' Then '05' Else '-1' End) As TeamMode "
            'Else
            '    strQry &= " ISNULL((" & POFxn.GetLRTeamMode("Inv", CommonFxn.User.ID) & "),'-1') As TeamMode "
            'End If

            'strQry &= " From POHdr " & _
            '    " Inner Join AssoHeader c on c.pRowID = POHdr.CustomerID " & _
            '    " Inner Join AssoHeader v on v.pRowID = POHdr.VendorID " & _
            '    " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
            '    " Left Join AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
            '    " Left Join GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
            '    " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
            '    " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
            '    " Left Join SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
            '    " Where POHdr.pRowID = '" & Trim(strPOID) & "' "
            'If CommonFxn.User.ContactType = 1 Then          ' Customer
            '    strQry &= " And POHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
            '    If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            'ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            '    strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
            '    If Trim(CommonFxn.User.AssoContactID) <> "" Then strQry &= " And POHdr.MerchID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            'End If
            'strQry &= " ISNULL((" & POFxn.GetLRTeamMode("Inv", CommonFxn.User.ID) & "),'-1') As TeamMode, "
            '' -------------------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayData()
            Response.Write("<table cellpadding='2' cellspacing='0' width='100%' border='0'>")
            ' ----- Form Caption ----------------------------------------------------
            Response.Write("<tr class='GroupHead' height='22'>")
            Response.Write("<td nowrap align='left' colspan='6'><a id='Top' class='GroupHead'>&nbsp;Raise An Invoice</a></td>")
            Response.Write("<td noWrap align='right'>")
            Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick='javascript:Close()'/>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            ' ----- PO No. & Date ---------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("<input type='hidden' name='hdPOID' id='hdPOID' value='" & Trim(strPOID) & "' />")
            Response.Write("<input type='hidden' name='hdPOType' id='hdPOType' value='' />")
            Response.Write("<input type='text' name='txtFedPONo2' id='txtFedPONo2' value='' style='width:0px; width:0px' onfocus='javascript:InvoicePOSelected()' />")
            Response.Write("&nbsp;PO No.&nbsp;<sup>*</sup>&nbsp;</td>")
            Response.Write("<td nowrap width='38%' class='BorderBottom'>")
            Response.Write("<input type='text' name='txtFedPONo' id='txtFedPONo' value='" & Trim(strPONo) & "' onchange='javascript:LoadInvoicePODetails(1)' class='InputNoBorder questext2' style='width:100%' TabIndex='1' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderBottom questext2'>")
            Response.Write("<img style='cursor: pointer' onclick='OpenInvoicePOHelp()' alt='Select PO' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgAddPOHelp' TabIndex='28' />")
            Response.Write("</td>")

            Response.Write("<td id='tdLblShipTo' nowrap width='1%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtShipTo' nowrap width='39%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdLblPOTypeDs'nowrap width='20%' colspan='2' valign='middle' class='BorderRight BorderBottom ErrorMessage Bold'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            ' ----- Customer, Buyer PO No. & Date -----------------------------------
            Response.Write("<tr id='trPODtl' style='display:none'>")
            Response.Write("<td id='tdLblCustomer' nowrap width='1%' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtCustomer' nowrap width='39%' colspan='2'valign='top'  class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdLblBuyerPONo' nowrap width='1%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtBuyerPONo' nowrap width='39%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdLblBuyerPODt' nowrap width='1%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtBuyerPODt' nowrap width='19%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            ' ----- Vendor, Temp PO No. & Date --------------------------------------
            Response.Write("<tr id='trPODtl' style='display:none'>")
            Response.Write("<td id='tdLblVendor' nowrap width='1%' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtVendor' nowrap width='39%' colspan='2' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdLblIIPONo' nowrap width='1%' valign='top'  class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtIIPONo' nowrap width='39%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdLblReciptDate' nowrap width='1%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtReciptDate' nowrap width='19%' valign='top'class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            ' ----- Team, MR, & LR --------------------------------------------------
            Response.Write("<tr id='trPODtl' style='display:none'>")
            Response.Write("<td id='tdLblTeam' nowrap width='1%' valign='top' class='BorderLeft BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtTeam' nowrap width='39%' colspan='2' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdLblMR' nowrap width='1%' valign='top'  class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtMR' nowrap width='39%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdLblLR' nowrap width='1%' valign='top' class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("<td id='tdTxtLR' nowrap width='19%' valign='top'class='BorderRight BorderBottom questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            ' ----- Invoice No, Date ------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderLeft BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & strInvoiceNoCaption & "&nbsp;" & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("71"), "<sup>*</sup>", ""))
            Response.Write("</td>")
            Response.Write("<td width='39%' colspan='4' valign='middle' class='BorderRight BorderBottom'>")
            Response.Write("<input type='text' id='txtInvNo' name='txtInvNo' maxlength=50 class='InputNoBorder questext2 Bold' " & IIf(CommonFxn.CodeGenerationLogic.IsFeedable("71"), " ", "readonly") & " value='" & Replace(strInvNo, "'", "&#39;") & "' style='width: 100%' TabIndex='3' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' valign='middle' class='BorderRight BorderBottom questext2'>&nbsp;Dated<sup>*</sup></td>")
            Response.Write("<td nowrap width='19%' class='BorderRight BorderBottom'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtInvDate", "hdInvDate", Trim(strInvDt), , , True, , , , FrontCommon.ShowMode.OnMouseOver))
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            ' -----------------------------------------------------------------------
            Response.Write("<tr id='trErrorMsg' style='display:none'>")
            Response.Write("<td id='tdErrorMsg' colspan='7' align='left' class='ErrorMessage Bold'></td>")
            Response.Write("</tr>")

            Response.Write("<tr><td colspan='7' align='center' class='FourPX'>&nbsp;")
            Response.Write("<input type='button' name='btnRaiseInvoice' id='btnRaiseInvoice' value='Raise Invoice' onclick='RaiseInvoiceNow()' class='InputButtonBorder XXSmall' style='WIDTH: 120px; HEIGHT: 20px; margin-top: 2px; margin-bottom: 2px; display:none; ' />")
            Response.Write("&nbsp;</td></tr>")
            ' -----------------------------------------------------------------------
            '========================================================================
            If blnAssoInv Then
                Dim strScript = "JavaScript:jsOpenHelp('1046','txtAssoInv','hdAssoInv','btnAssoInv')"
                Response.Write("<tr><td colspan='7' align='center' class='FourPX'>&nbsp;")
                Response.Write("<input type='button' name='btnCopyInvFromAss' id='btnCopyInvFromAss' value='Copy Associate Invoice ' onclick=" & strScript & " class='InputButtonBorder XXSmall' style='WIDTH: 150px; HEIGHT: 20px; margin-top: 2px; margin-bottom: 2px; ' />")
                Response.Write("&nbsp;</td></tr>")
            End If
            '========================================================================
            ' ----- Footer ----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='7' valign='middle' class='BorderPageBottom silver XXSmall Italic'>")
            Response.Write("All dates are in " & IIf(intDtFormat = 2, "MM/dd/yyyy", "dd/MM/yyyy") & " Format&nbsp;</font> ")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetInvoicePODetails(ByVal strPORef As String, Optional ByVal intCodeType As Int16 = 0) As String
            If Trim(strPORef) = "" Then Return ""

            Dim intPOTypeID As Integer
            Dim strQry, strValue, strCaptionConfigPrefix As String
            Dim IsPOApprovalEnabled As Boolean
            Dim ds00 As DataSet
            Dim dOrderQty, dInspectedTD, dShippedTD As Double

            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            ' -- Load PO Details ------------------------------------------------------
            strQry = " Select POHdr.pRowID As POID, POHdr.POType, POHdr.IIPONo, POHdr.ReciptDate,  " & _
                " POHdr.BuyerPONo + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, POHdr.Status As POStatus, " & _
                " ISNULL(POHdr.CustomerID,'') As CustomerID, ISNULL(c.DisplayName,'') As Customer, ISNULL(Dept.MainDescr,'') as Department, " & _
                " ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(v.DisplayName,'') As Vendor, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') As CompanyName, " & _
                " ISNULL(Team.TeamDescr,'') as Team, ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(POHdr.LRID,'') As LRID, ISNULL(umLR.UserName,'') as LR, " & _
                " ISNULL(POInv.OrderQty,0) As OrderQty, ISNULL(POInv.InspectedTD,0) As InspectedTD, ISNULL(POInv.ShippedTD,0) As ShippedTD, "

            If CommonFxn.User.ContactType > 0 Then          ' Customer / Vendor
                strQry &= " 1 As TeamMode "
            Else
                strQry &= " ISNULL((Select Count(*) From UserTeams " & _
                    "           Where (UserTeams.UserType = '05' Or UserTeams.SubTeamID = POHdr.LRID) " & _
                    "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),0) As TeamMode "
            End If

            strQry &= " FROM POHdr " & _
                " INNER JOIN AssoHeader c on c.pRowID = POHdr.CustomerID " & _
                " INNER JOIN AssoHeader v on v.pRowID = POHdr.VendorID " & _
                " LEFT JOIN AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " LEFT JOIN AssoDepartment BuyDept On BuyDept.AssoMainID = c.AssociateTypeID And BuyDept.AssoID = c.pRowID And BuyDept.pRowID = POHdr.DeptID " & _
                " LEFT JOIN GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " LEFT JOIN TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " LEFT JOIN SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " LEFT JOIN SubTeamHeader umLR on umLR.pRowID = POHdr.LRID " & _
                " LEFT JOIN (Select tbl.POID, tbl.POItemHdrID, SUM(tbl.OrderQty) As OrderQty, SUM(tbl.InspectedTD) As InspectedTD, SUM(tbl.ShippedTD) As ShippedTD " & _
                "               From (" & POFxn.GetShippablePOView(True, True) & ") tbl " & _
                "               Where 1=1 /*tbl.InspectedTD > tbl.ShippedTD */" & _
                "               Group by tbl.POID, tbl.POItemHdrID " & _
                "            ) POInv on POInv.POID = POHdr.pRowID And POInv.OrderQty > POInv.ShippedTD " & _
                " WHERE 1=1  and poInv.orderqty>0 "

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strQry &= " And POHdr.CustomerID = '" & Trim(CommonFxn.User.ContactID) & "' And (Convert(int, POHdr.POType) < 50) "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' And (Convert(int, POHdr.POType) < 20 Or Convert(int, POHdr.POType) > 50) "
            End If

            If intCodeType > 0 Then
                strQry &= " And (POHdr.BuyerPONo = '" & Replace(strPORef, "'", "''") & "'   " & _
                    " Or POHdr.IIPONo = '" & Replace(strPORef, "'", "''") & "' " & _
                    " Or POHdr.IIPONo = '" & Replace(FrontObject.PadZeros(strPORef, 3), "'", "''") & "' " & _
                    " Or POHdr.pRowID = '" & Replace(strPORef, "'", "''") & "' " & _
                    " Or POHdr.pRowID = '" & Replace(FrontObject.PadZeros(strPORef, 3), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (POHdr.pRowID = '" & Replace(strPORef, "'", "''") & "')  "
            End If
            strQry &= " Order by POHdr.recAddDt Desc, POHdr.pRowID Desc "
            ds00 = CommonFxn.GetData(strQry)
            If ds00.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------

            ' -- Build Return Values --------------------------------------------------
            intPOTypeID = Val(ds00.Tables(0).Rows(0).Item("POType"))
            strCaptionConfigPrefix = "76~" & IIf(intPOTypeID < 50, "21", "31") & "~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~" & IIf(intPOTypeID < 50, "21", "31") & "~08")) > 0

            ' PO ID
            strValue = Trim(ds00.Tables(0).Rows(0).Item("POID"))
            dOrderQty = FrontObject.ComputeDataTable(ds00.Tables(0), "SUM(OrderQty)", "1=1")
            dInspectedTD = FrontObject.ComputeDataTable(ds00.Tables(0), "SUM(InspectedTD)", "1=1")
            dShippedTD = FrontObject.ComputeDataTable(ds00.Tables(0), "SUM(ShippedTD)", "1=1")
            ' Error Message
            If Val(ds00.Tables(0).Rows(0).Item("TeamMode")) < 0 Then
                strValue &= Chr(252) & "88" _
                    & Chr(252) & "You are not a member of " & Trim(ds00.Tables(0).Rows(0).Item("LR")) & " team. Cannot Raise Invoice"
            ElseIf Val(ds00.Tables(0).Rows(0).Item("POStatus")) <> IIf(IsPOApprovalEnabled, 70, 0) Then
                strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("POStatus")) _
                    & Chr(252) & "The purchase order is "
                If Val(ds00.Tables(0).Rows(0).Item("POStatus")) = 50 Then
                    strValue &= "Cancelled"
                ElseIf Val(ds00.Tables(0).Rows(0).Item("POStatus")) = 65 Then
                    strValue &= "Closed"
                Else : strValue &= "On Hold"
                End If
                strValue &= ". Cannot Raise Invoice"
            ElseIf dOrderQty <= dShippedTD And dShippedTD > 0 Then
                strValue &= Chr(252) & "89" _
                    & Chr(252) & "The purchase order is already shipped. Cannot Raise Invoice"
            ElseIf dInspectedTD <= dShippedTD Then
                If CommonFxn.GetValidationValue(38) = 1 Then
                    strValue &= Chr(252) & "90" _
                        & Chr(252) & "The PO TnA is still pending. Cannot Raise Invoice"
                ElseIf CommonFxn.GetValidationValue(38) = 0 Then
                    strValue &= Chr(252) & "90" _
                        & Chr(252) & "The purchase order is yet not inspected. Cannot Raise Invoice"
                End If
            Else : strValue &= Chr(252) & "0" & Chr(252) & ""
            End If

            ' PO Type
            strValue &= Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("POType")) _
                & Chr(252) & POFxn.GetPOTypeDescr("", Trim(ds00.Tables(0).Rows(0).Item("POType")))

            ' Temp PO No. & Date
            strValue &= Chr(252) & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(intPOTypeID < 50, "72~21~21", "72~31~31"))) _
               & Chr(252) & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "BPO" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("POID")) & Chr(34) & ", " & Chr(34) & IIf(intPOTypeID < 50, "301015000", "302015000") & Chr(34) & ")'>" _
                    & Trim(ds00.Tables(0).Rows(0).Item("IIPONo")) & "</a>" _
               & Chr(252) & IIf(intPOTypeID < 50, "Receipt Date", "Issue Date") _
               & Chr(252) & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("ReciptDate"), intDtFormat, True)

            ' Buyer PO No. & Date
            strValue &= Chr(252) & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " No." _
               & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("BuyerPONo")) _
               & Chr(252) & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & " Date" _
               & Chr(252) & CommonFxn.DateCheck.DateToString(ds00.Tables(0).Rows(0).Item("BuyerPODt"), intDtFormat, True)

            ' Customer
            If intPOTypeID < 50 Then
                strValue &= Chr(252) & "Customer" & Chr(252) _
                    & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "01" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("CustomerID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                    & Trim(ds00.Tables(0).Rows(0).Item("Customer"))
                If Trim(ds00.Tables(0).Rows(0).Item("Department")) <> "" Then
                    strValue &= "<br />&nbsp;<smaller>[" & Trim(ds00.Tables(0).Rows(0).Item("Department")) & "]</smaller>"
                End If
                strValue &= "</a>"
            Else
                strValue &= Chr(252) & "Company" & Chr(252) _
                    & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("CompanyID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                    & Trim(ds00.Tables(0).Rows(0).Item("CompanyName")) & "</a>"
            End If

            ' Vendor
            If intPOTypeID < 20 Or intPOTypeID > 50 Then
                strValue &= Chr(252) & "Vendor" & Chr(252) _
                    & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("VendorID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                    & Trim(ds00.Tables(0).Rows(0).Item("Vendor")) & "</a>"
            Else
                strValue &= Chr(252) & "Company" & Chr(252) _
                    & "<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "91" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("CompanyID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                    & Trim(ds00.Tables(0).Rows(0).Item("CompanyName")) & "</a>"
                If intPOTypeID = 41 Then
                    strValue &= "<br />&nbsp;<smaller>[<a class='questext' href='javascript:CallForm(" & Chr(34) & "ASSE" & Chr(34) & ", " & Chr(34) & "02" & Chr(34) & ", " & Chr(34) & Trim(ds00.Tables(0).Rows(0).Item("VendorID")) & Chr(34) & ", " & Chr(34) & Chr(34) & ")'>" _
                        & Trim(ds00.Tables(0).Rows(0).Item("Vendor")) & "</a>]</smaller>"
                End If
            End If

            strValue &= Chr(252) & "Division" & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("Team")) _
                & Chr(252) & "M R" & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("MR")) _
                & Chr(252) & "L R" & Chr(252) & Trim(ds00.Tables(0).Rows(0).Item("LR"))
            strValue &= Chr(252) & IIf(Trim(ds00.Tables(0).Rows(0).Item("BuyerPONo")) <> "", Trim(ds00.Tables(0).Rows(0).Item("BuyerPONo")), Trim(ds00.Tables(0).Rows(0).Item("IIPONo")))
            ' -------------------------------------------------------------------------

            strValue &= Chr(252) & GetShipToAddresses(ds00.Tables(0).Rows(0))
            Return strValue
        End Function
        Private Function GetShipToAddresses(ByVal drPO As DataRow) As String
            Dim strQry, strView As String
            Dim ds01 As DataSet

            ' -- Check if Any Item have No ShipTo Break-up ----------------------------
            strQry = " Select Count(*) From POItemHdr " & _
                " Where POItemHdr.POID = '" & drPO.Item("POID") & "' " & _
                "       And POItemHdr.pRowID not in (Select POItemHdrShipToDtl.POItemHdrID " & _
                "                       From POItemHdrShipToDtl Where POItemHdrShipToDtl.POItemHdrID = POItemHdr.pRowID) "
            ds01 = CommonFxn.GetData(strQry)
            ' -------------------------------------------------------------------------

            ' -- Load Ship To Addresses as per the Item distribution ------------------
            strView = ""
            If CommonFxn.GetValidationValue(38) = 0 Then
                strView = "ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When POItemDtl.QtySet <= 0 Then 1 Else POItemDtl.QtySet End)) As AcceptedSetQty " & _
                    " From POItemDtl " & _
                    " Left Join (Select QRP.POItemDtlRowID, QRShp.ShipToID, Sum(QRShp.AcceptedQty) As AcceptedQty From QRPOItemDtl QRP " & _
                    "	 		    Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                    "	                    And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50') " & _
                    "	 		    Inner Join QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRP.pRowID " & _
                    "	 		    Group by QRP.POItemDtlRowID, QRShp.ShipToID) tbl " & _
                    "       On tbl.POItemDtlRowID = POItemDtl.pRowID And tbl.ShipToID = POItemHdrShipToDtl.ShipToID " & _
                    " Where POItemDtl.POItemHdrID = POItemHdr.pRowID),0)"
            Else : strView = "POItemHdrShipToDtl.OrderQty"
            End If
            ' -------------------------------------------------------------------------

            ' -- Load Ship To Addresses as per the Item distribution ------------------
            strQry = " Select ShipToName = (Case When aAddr.chrVal1 <> '' Then aAddr.chrVal1 Else aAddr.DisplayName End), " & _
                " t.ShipToID, 1 as recType, aAddr.ShipToSeq As SeqNo " & _
                " From (Select POItemHdrShipToDtl.ShipToID, POItemHdrShipToDtl.OrderQty, " & _
                "           InspectedTD = (Case When Convert(int, POHdr.POType) > 20 Or " & Val(CommonFxn.GetValidationValue(38)) & " > 0 " & _
                "                       Then POItemHdrShipToDtl.OrderQty Else " & strView & " End), " & _
                "           ShippedTD = ISNULL((Select Sum(AnyInvItem.ShippedQty) From InvoicePODtl AnyInvItem " & _
                "  	                Inner Join InvoiceHdr AnyInvHdr on AnyInvHdr.pRowID = AnyInvItem.InvHdrID " & _
                "  	                        And AnyInvHdr.IsShipTo = 1 And AnyInvHdr.ShipTo = POItemHdrShipToDtl.ShipToID " & _
                "  	                        And AnyInvHdr.Status in ('00', '20') " & _
                "  	                Where AnyInvItem.POItemHdrID = POItemHdr.pRowID),0) " & _
                "           From POItemHdrShipToDtl " & _
                "           Inner Join POItemHdr on POItemHdr.pRowID = POItemHdrShipToDtl.POItemHdrID " & _
                "           Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                "           Where POItemHdr.POID = '" & drPO.Item("POID") & "' " & _
                "       ) t " & _
                " Inner Join AssoAddress aAddr on aAddr.pRowID = t.ShipToID " & _
                " Where t.ShippedTD < t.OrderQty And t.ShippedTD < t.InspectedTD " & _
                " Group by (Case When aAddr.chrVal1 <> '' Then aAddr.chrVal1 Else aAddr.DisplayName End), t.ShipToID, aAddr.ShipToSeq "

            If ds01.Tables(0).Rows(0).Item(0) > 0 Then
                strQry &= " UNION Select '[Same as Customer]', Convert(char(10),''), 0, 0 "
            End If
            strQry &= " Order by recType, SeqNo, ShipToName "
            ds01 = CommonFxn.GetData(strQry)
            ' -------------------------------------------------------------------------
            If ds01.Tables(0).Rows.Count < 1 Then Return ""
            If ds01.Tables(0).Rows.Count < 2 And Trim(ds01.Tables(0).Rows(0).Item("ShipToID")) = "" Then Return ""
            GetShipToAddresses = FrontObject.BuildHTMLCombo(ds01.Tables(0), "choShipTo", "", "", 0, ds01.Tables(0).Rows.Count > 1)
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strQry, strFinYearID As String
            Dim dtPO As DataTable

            ' ============== Get Values ============================================================================
            ' -- Get Form Values to Datatables ----------------------------------------------
            strInvID = ""
            strPOID = Trim(Request("hdPOID"))
            strPONo = Trim(Request("txtFedPONo"))
            strInvNo = Trim(Request("txtInvNo"))
            strInvDt = Trim(Request("txtInvDate"))
            strShipToID = Trim(Request("choShipTo"))
            strFinYearID = CommonFxn.GetFiscalYear(strInvDt, , 0).Item("FiscalYearID")
            If Trim(strFinYearID) = "" Then
                ErrorCode2Msg("Fiscal Year is not defined!")
                Exit Sub
            End If

            dtPO = GetPOHeader()
            If dtPO.Rows.Count < 1 Then
                ErrorCode2Msg("Incorrect does not exist!")
                Exit Sub
            End If
            intPOTypeID = Val(dtPO.Rows(0).Item("POType"))
            dtPO.Rows(0).Item("ConRateINR") = CommonFxn.GetCurrencyConversionRate(dtPO.Rows(0).Item("CurrencyID"))
            dtPO.Rows(0).Item("POLogStatusID") = Trim(FrontObject.RetrieveInfo("GenMst", "GenID='370' and numVal1=1", "pGenRowID", True, "recDt Desc"))
            ' -------------------------------------------------------------------------------

            ' -- Load Port of Discahege -----------------------------------------------------
            If Trim(strShipToID) <> "" Then
                dtPO.Rows(0).Item("PortofDischarge") = FrontObject.RetrieveInfo("AssoAddress", "pRowID = '" & strShipToID & "' ", "ISNULL(PortofDischargeID,'')")
            End If
            ' -------------------------------------------------------------------------------

            ' -- Server side Validation -----------------------------------------------------
            If CommonFxn.CodeGenerationLogic.IsFeedable("71") Then
                strQry = " Select pRowID From InvoiceHdr " & _
                    " Where InvNo = '" & Replace(strInvNo, "'", "''") & "' " & _
                    "       And FinYearID " & IIf(Trim(strFinYearID) = "", " is null", " = '" & Trim(strFinYearID) & "'") & " "
                If intPOTypeID > 20 And intPOTypeID < 30 Then
                    strQry &= " And CompanyID = '" & dtPO.Rows(0).Item("CompanyID") & "' "
                Else
                    strQry &= " And VendorID = '" & dtPO.Rows(0).Item("VendorID") & "' "
                End If
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Duplicate " & strInvoiceNoCaption & "!")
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

            strInvID = CommonFxn.GenerateNewID("InvoiceHdr")
            If Trim(strInvNo) = "" Then strInvNo = FrontObject.removeZeros(strInvID, 3)
            strQry = " Insert into InvoiceHdr ( pRowID, LocID, POType, InvNo, InvDt, /* ETD, ExFactoryDt, */ " & _
                " CustomerID, VendorID, CompanyID, FinYearID, LRID, IsShipTo, ShipTo, BillTo, " & _
                " NotifyPartyID, CustomerBankID, VendorBankID, " & _
                " PreCarrigeBy, PlaceReceipt, ShipVia, PortofLoading, PortofDischarge, FinalDestinaton, " & _
                " LCNo, PaymentID, CurrencyID, ConRateINR, POLogID, " & _
                " Status, recEnable, recDirty, recAddUser, recUser, vPOAdvances, vPOAdvancesINR) " & _
                " Values ('" & strInvID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & Format(intPOTypeID, "00") & "', " & _
                " '" & Replace(Trim(strInvNo), "'", "''") & "', " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(strInvDt, 0) & ", " & _
                " /* " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPO.Rows(0).Item("ETD"), intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtPO.Rows(0).Item("ExFactory"), intDtFormat), intDtFormat) & ", " & _
                " */ " & IIf(Trim(dtPO.Rows(0).Item("CustomerID")) = "", "Null", "'" & dtPO.Rows(0).Item("CustomerID") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("VendorID")) = "", "Null", "'" & dtPO.Rows(0).Item("VendorID") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("CompanyID")) = "", "Null", "'" & dtPO.Rows(0).Item("CompanyID") & "'") & ", " & _
                " " & IIf(Trim(strFinYearID) = "", "Null", "'" & Trim(strFinYearID) & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("LRID")) = "", "Null", "'" & dtPO.Rows(0).Item("LRID") & "'") & ", " & _
                " " & IIf(Trim(strShipToID) = "", "0", "1") & ", " & _
                " " & IIf(Trim(strShipToID) = "", IIf(Trim(dtPO.Rows(0).Item("ShipTo")) = "", "Null", "'" & dtPO.Rows(0).Item("ShipTo") & "'"), "'" & Trim(strShipToID) & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("BillTo")) = "", "Null", "'" & dtPO.Rows(0).Item("BillTo") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("ForwarderID")) = "", "Null", "'" & dtPO.Rows(0).Item("ForwarderID") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("CustomerBankID")) = "", "Null", "'" & dtPO.Rows(0).Item("CustomerBankID") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("VendorBankID")) = "", "Null", "'" & dtPO.Rows(0).Item("VendorBankID") & "'") & ", " & _
                " " & _
                " '" & Replace(Trim(dtPO.Rows(0).Item("PreCarrigeBy")), "'", "''") & "', " & _
                " '" & Replace(Trim(dtPO.Rows(0).Item("PlaceReceipt")), "'", "''") & "', " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("ShipVia")) = "", "Null", "'" & dtPO.Rows(0).Item("ShipVia") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("PortofLoading")) = "", "Null", "'" & dtPO.Rows(0).Item("PortofLoading") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("PortofDischarge")) = "", "Null", "'" & dtPO.Rows(0).Item("PortofDischarge") & "'") & ", " & _
                " '" & Replace(Trim(dtPO.Rows(0).Item("FinalDestinaton")), "'", "''") & "', " & _
                " " & _
                " '" & Replace(Trim(dtPO.Rows(0).Item("LCNo")), "'", "''") & "', " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("PaymentID")) = "", "Null", "'" & dtPO.Rows(0).Item("PaymentID") & "'") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("CurrencyID")) = "", "Null", "'" & dtPO.Rows(0).Item("CurrencyID") & "'") & ", " & _
                " " & dtPO.Rows(0).Item("ConRateINR") & ", " & _
                " " & IIf(Trim(dtPO.Rows(0).Item("POLogStatusID")) = "", "Null", "'" & dtPO.Rows(0).Item("POLogStatusID") & "'") & ", " & _
                " " & _
                " '00', 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                " " & IIf(blnPOAdvanceApplicable, Val(dtPO.Rows(0).Item("vAdditionalCharges")), 0) & ", " & _
                " " & IIf(blnPOAdvanceApplicable, Val(dtPO.Rows(0).Item("vAdditionalCharges")) * Val(dtPO.Rows(0).Item("ConRateINR")), 0) & ") "
            If CommonFxn.ExecuteQuery(strQry, strInvID, "Insertion", "InvoiceHdr") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Invoice Header!!")
                strInvID = ""
                Exit Sub
            End If
            ' -- Genrate Invoice No. --------------------------------------------------------
            If Not CommonFxn.CodeGenerationLogic.GenerateNumber("71", strInvID, strOptionID) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate " & Trim(strInvoiceNoCaption) & "!")
                strInvID = ""
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' -- Save Item Details ----------------------------------------------------------
            If Not GetAndInsertPOItems(True) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' -------------------------------------------------------------------------------

            ' -- Update Invoice Values ------------------------------------------------------
            If intPOTypeID = 26 Or intPOTypeID = 76 Then
                POFxn.RecalculateInvoiceValuesDomestic(strInvID)
            Else
                POFxn.RecalculateInvoiceValues(strInvID)
            End If
            If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~71~52")) < 1 Then
                POFxn.UpdateShipValue(strInvID, 1)
            End If
            ' -------------------------------------------------------------------------------

            If blnPOAdvanceApplicable AndAlso Val(dtPO.Rows(0).Item("advPayment_Status")) = 1 Then
                If Not UpdatePOAdvanceStatus() Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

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
            strQry = "Select POType, ISNULL(CustomerID,'') As CustomerID, " & _
                " ISNULL(POHdr.VendorID,'') As VendorID, ISNULL(POHdr.CompanyID,'') As CompanyID, " & _
                " ISNULL(LRID,'') As LRID, ISNULL(PaymentID,'') As PaymentID, ISNULL(CurrencyID,'') As CurrencyID,  " & _
                " ISNULL(ShipTo,'') As ShipTo, ISNULL(BillTo,'') As BillTo, " & _
                " ISNULL(ForwarderID,'') As ForwarderID, LCNo, Convert(float, 0) As ConRateINR, Convert(char(10), '') As POLogStatusID, " & _
                " ISNULL(VendorBankID,'') As VendorBankID, ISNULL(CustomerBankID, '') As CustomerBankID, " & _
                " Convert(datetime, null) As ETD, Convert(datetime, null) As ExFactory, " & _
                " Convert(varchar(100), '') As PreCarrigeBy, Convert(varchar(100), '') As PlaceReceipt, " & _
                " Convert(char(10), '') As PortofLoading, Convert(char(10), '') As PortofDischarge, " & _
                " Convert(char(10), '') As ShipVia, Convert(varchar(100), '') As FinalDestinaton, " & _
                " vAdditionalCharges = Case When ISNULL(advPayment_Status,0) = 1 Then vAdditionalCharges Else 0 End, ISNULL(advPayment_Status,0) As advPayment_Status " & _
                " From POHdr " & _
                " Where pRowID = '" & Trim(strPOID) & "' " & _
                "               " & Chr(253) & "            " & _
                " Select TOP 1 ISNULL(PortofLoadingID,'') As PortofLoadingID, ISNULL(PortofDischargeID,'') As PortofDischargeID, " & _
                " ISNULL(ShipModeID,'') As ShipModeID, ISNULL(Destination,'') As Destination, " & _
                " ExFactory, ETD " & _
                " " & _
                " From POItemHdr " & _
                " Where POID = '" & Trim(strPOID) & "' Order by pRowID "
            ds = CommonFxn.GetData(strQry)
            ' -------------------------------------------------------------------------------

            ' ------ Set Voyage Details -----------------------------------------------------
            If ds.Tables(0).Rows.Count > 0 And ds.Tables(1).Rows.Count > 0 Then
                ds.Tables(0).Rows(0).Item("PortofLoading") = ds.Tables(1).Rows(0).Item("PortofLoadingID")
                ds.Tables(0).Rows(0).Item("PortofDischarge") = ds.Tables(1).Rows(0).Item("PortofDischargeID")
                ds.Tables(0).Rows(0).Item("ShipVia") = ds.Tables(1).Rows(0).Item("ShipModeID")
                ds.Tables(0).Rows(0).Item("FinalDestinaton") = ds.Tables(1).Rows(0).Item("Destination")
                ds.Tables(0).Rows(0).Item("ExFactory") = ds.Tables(1).Rows(0).Item("ExFactory")
                ds.Tables(0).Rows(0).Item("ETD") = ds.Tables(1).Rows(0).Item("ETD")
            End If
            ' -------------------------------------------------------------------------------
            Return ds.Tables(0)
        End Function

        Private Function UpdatePOAdvanceStatus() As Boolean
            Dim strQry, strPRowID As String
            Dim ds As DataSet
            strQry = "Select ISNULL(advPayment_Status,0) As POAdvanceStatus, vAdditionalCharges " & _
                " From POHdr WHere pRowID = '" & Trim(strPOID) & "'"
            ds = CommonFxn.GetData(strQry)
            If ds Is Nothing OrElse ds.Tables(0).Rows.Count < 1 OrElse ds.Tables(0).Rows(0).Item("POAdvanceStatus") <> 1 Then Return True

            strQry = "Update POHdr Set " & _
                " advPayment_Status = 2, " & _
                " recDt = getDate(), " & _
                " recUser = '" & CommonFxn.User.ID & "'" & _
                " From POHdr " & _
                " Where pRowID = '" & Trim(strPOID) & "' And ISNULL(advPayment_Status,0) = 1 And vAdditionalCharges > 0"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            strPRowID = CommonFxn.GenerateNewID("InvoicePOAdvanceDtl")
            strQry = "Insert Into InvoicePOAdvanceDtl (pRowID, LocID, POID, InvoiceHdrID, POAdvanceAdjustedAmt, recAdduser, recUser)" & _
                " Values ( " & _
                " '" & strPRowID & "'," & _
                " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                " '" & Trim(strPOID) & "', " & _
                " '" & strInvID & "', " & _
                " " & Val(ds.Tables(0).Rows(0).Item("vAdditionalCharges")) & ", " & _
                " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "' " & _
                ")"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Return True
        End Function

        Private Function GetAndInsertPOItems(Optional ByVal OpenPOOnly As Boolean = False) As Boolean
            Dim strQry, strView, strpNewRowID As String
            Dim dtPODtl As DataTable

            ' ============== Load PO Item Details ==================================================================
            ' ------- Inspected-T-D - Only for Coordination Order --------
            If CommonFxn.GetValidationValue(38) = 1 Then                ' Aginst Inspection done in PO TnA
                strView = " (Case " & _
                    "   When (Select Count(*) From POItemDtl pDtl " & _
                    "           Inner Join POTnA pTnA on pTnA.POItemDtlRowID = pDtl.pRowID " & _
                    "                   And pTnA.ActivityID = 'SYS0000003' And pTnA.ActualDt is not null " & _
                    "           Where pDtl.POItemHdrID = Hdr.pRowID) > 0 " & _
                    "   Then Hdr.Qty Else 0 End) "
            Else            ' If CommonFxn.GetValidationValue(38) = 0 Then                ' Aginst QR
                strView = " ISNULL((Select MIN(ISNULL(tbl.AcceptedQty,0) / (Case When QRPO.QtySet <= 0 Then 1 Else QRPO.QtySet End)) As AcceptedSetQty " & _
                    " 	    From POItemDtl QRPO " & _
                    " 	    Left Join (Select QRP.POItemDtlRowID, Sum(" & IIf(Trim(strShipToID) <> "", "QRShp", "QRP") & ".AcceptedQty) As AcceptedQty " & _
                    " 		            From QRPOItemDtl QRP " & _
                    " 		            Inner Join QRFeedbackhdr QRH on QRH.pRowID = QRP.QRHdrID " & _
                    "                           And QRH.ActivityID = 'SYS0000003' And QRH.Status in ('40','45','50') " & _
                    " 		            " & IIf(Trim(strShipToID) <> "", "Inner Join QRPOItemShipToDtl QRShp on QRShp.QRPOItemDtlID = QRP.pRowID And QRShp.ShipToID = '" & Trim(strShipToID) & "' ", "") & " " & _
                    " 		            Group by QRP.POItemDtlRowID) tbl On tbl.POItemDtlRowID = QRPO.pRowID " & _
                    " 	    Where QRPO.POItemHdrID = Hdr.pRowID),0) "
            End If
            ' ------------------------------------------------------------

            '------------Load PO Item details----------------------------
            strQry = " Select " & _
                " ISNULL(Hdr.pRowID,'') as POHdrRowID, "
            If blnPrePack Then
                strQry &= " (Case When ISNULL(Hdr.PPKTotal,0) > 0 Then ISNULL(Hdr.PPKTotal,0) Else ISNULL(" & IIf(Trim(strShipToID) = "", "Hdr.Qty", "Hdr2.OrderQty") & ",0) End) As OrderQty,"
            Else
                strQry &= " ISNULL(" & IIf(Trim(strShipToID) = "", "Hdr.Qty", "Hdr2.OrderQty") & ",0) As OrderQty, "
            End If

            strQry &= " " & IIf(blnPrePack, " (Case When ISNULL(Hdr.PPKPrice,0) > 0 Then ISNULL(Hdr.PPKPrice,0) Else ISNULL(Hdr.Price,0) End)", " ISNULL(Hdr.Price,0)") & " As Price, " & _
                " ISNULL((Select Sum(AnyInvItem.ShippedQty) " & _
                " 	    From InvoicePODtl AnyInvItem " & _
                " 	    Inner Join InvoiceHdr AnyInvHdr on AnyInvHdr.pRowID = AnyInvItem.InvHdrID " & _
                "         	    And AnyInvHdr.Status in ('00', '20') " & _
                "         	    " & IIf(Trim(strShipToID) = "", "", "And AnyInvHdr.ShipTo = Hdr2.ShipToID") & " " & _
                " 	    Where AnyInvItem.POItemHdrID = Hdr.pRowID),0) As ShippedTD, " & _
                " " & _
                " InspectedTD = (Case When Convert(int, PO.POType) > 20 Or " & Val(CommonFxn.GetValidationValue(38)) & " > 1 " & _
                "                       Then Hdr.Qty Else " & strView & " End), " & _
                " " & _
                " umMR.AutoApprove " & _
                " From POHdr PO " & _
                " Inner Join POItemHdr Hdr on Hdr.POID = PO.pRowID "
            If (OpenPOOnly = True) Then
                strQry &= " And hdr.status in(0,20) "
            End If

            If Trim(strShipToID) <> "" Then
                strQry &= " Inner Join POItemHdrShipToDtl Hdr2 on Hdr2.POItemHdrID = Hdr.pRowID And Hdr2.ShipToID = '" & Trim(strShipToID) & "' "
            End If
            strQry &= " Left Join SubTeamHeader umMR on umMR.pRowID = PO.MRTeam " & _
                " Where PO.pRowID = '" & strPOID & "' "
            If Trim(strShipToID) = "" Then
                strQry &= " And Hdr.pRowID Not in (Select Hdr2.POItemHdrID From POItemHdrShipToDtl Hdr2 Where Hdr2.POItemHdrID = Hdr.pRowID) "
            End If

            ' --- To Load POs having Balance Qty to Ship ----------------
            strQry = " Select tbl.POHdrRowID, tbl.OrderQty, tbl.Price, tbl.ShippedTD, tbl.InspectedTD, tbl.AutoApprove " & _
                " From (" & strQry & ") tbl " & _
                " Where tbl.OrderQty > tbl.ShippedTD And tbl.InspectedTD > tbl.ShippedTD " & _
                " Order By tbl.POHdrRowID"
            ds = CommonFxn.GetData(strQry)
            dtPODtl = ds.Tables(0)
            If dtPODtl.Rows.Count < 1 Then
                ErrorCode2Msg("The purchase order has no balance quantity to ship.")
                Return False
            End If
            ' --------------------------------------------------------
            ' ======================================================================================================

            ' --- Build PO Item String -------------------------------
            Dim intI As Integer
            Dim dblOrderQty As Double
            For intI = 0 To dtPODtl.Rows.Count - 1
                If CommonFxn.GetValidationValue(38) = 0 Then                ' Aginst QR
                    dblOrderQty = System.Math.Min(dtPODtl.Rows(intI).Item("OrderQty") - dtPODtl.Rows(intI).Item("ShippedTD"), dtPODtl.Rows(intI).Item("InspectedTD") - dtPODtl.Rows(intI).Item("ShippedTD"))
                Else                                                        ' Aginst PO
                    dblOrderQty = dtPODtl.Rows(intI).Item("OrderQty") - dtPODtl.Rows(intI).Item("ShippedTD")
                End If

                strpNewRowID = CommonFxn.GenerateNewID("InvoicePODtl")
                strQry = " Insert into InvoicePODtl ( pRowID, LocID, InvHdrID, POItemHdrID, " & _
                    " ShippedQty, DiscountPer, DiscountAmt, Price, NetPrice, NetValue, recAddUser, recUser, MRApproval ) " & _
                    " Values ( '" & strpNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strInvID & "', '" & Trim(dtPODtl.Rows(intI).Item("POHdrRowID")) & "', " & _
                    " " & dblOrderQty & ", 0, 0, " & dtPODtl.Rows(intI).Item("Price") & ", " & _
                    " " & dtPODtl.Rows(intI).Item("Price") & ", " & (dblOrderQty * dtPODtl.Rows(intI).Item("Price")) & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "', " & _
                    " " & IIf(dtPODtl.Rows(intI).Item("AutoApprove") = 1, "getDate()", "null") & " ) "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not update Item details")
                    Return False
                End If
                If Not GetAndInsertSizeGroup(Trim(strpNewRowID), dtPODtl.Rows(intI).Item("POHdrRowID"), dtPODtl.Rows(intI).Item("Price")) Then
                    ErrorCode2Msg("Could not Update Invoice Size Break-up!!")
                    Return False
                End If
            Next
            ' --------------------------------------------------------
            Return True
        End Function
        Private Function GetAndInsertSizeGroup(ByVal strInvPODtlRowID As String, ByVal strPOItemHdrRowID As String, ByVal dblItemPrice As Double) As Boolean
            Dim Qry, strNewID As String
            Dim intLoop, intShippedQty As Integer
            Dim dblItemValue, dblAvgPrice As Double
            intShippedQty = 0 : dblItemValue = 0 : dblAvgPrice = 0

            Qry = " Select POSz.SizeID, ISNULL(POSz.Price,POItemHdr.Price) As Price, " & _
                " " & IIf(Trim(strShipToID) = "", "POSz.OrderQty", "Hdr2.OrderQty") & " " & _
                "   - ISNULL((Select SUM(InvSz.ShippedQty) " & _
                "       From InvoicePODtl InvPO  " & _
                "       Inner join InvoicePOSizeDtl InvSz On InvSz.InvPODtlID = InvPO.pRowID And InvSz.SizeID = POSz.SizeID " & _
                " 	    Inner Join InvoiceHdr InvHdr on InvHdr.pRowID = InvPO.InvHdrID " & _
                "         	    And InvHdr.Status in ('00', '20') " & _
                "         	    " & IIf(Trim(strShipToID) = "", "", "And InvHdr.ShipTo = Hdr2.ShipToID") & " " & _
                "       Where InvPO.POItemHdrID = POSz.POItemHdrID " & _
                "               And InvPO.pRowID <> '" & strInvPODtlRowID & "'),0) As ShippedQty " & _
                " From POItemHdrSizeDtl POSz " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POSz.POItemHdrID "
            If Trim(strShipToID) <> "" Then
                Qry &= " Inner Join POItemHdrShipToSizeDtl Hdr2 on Hdr2.POItemHdrID = POItemHdr.pRowID " & _
                    " And Hdr2.ShipToID = '" & Trim(strShipToID) & "' And Hdr2.SizeID = POSz.SizeID "
            End If
            Qry &= " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' "
            ds = CommonFxn.GetData(Qry)

            If ds.Tables(0).Rows.Count < 1 Then Return True

            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                If ds.Tables(0).Rows(intLoop).Item("ShippedQty") > 0 Then
                    strNewID = CommonFxn.GenerateNewID("InvoicePOSizeDtl")
                    Qry = "Insert into InvoicePOSizeDtl " & _
                            " ( pRowID, LocID, InvPODtlID, SizeID, ShippedQty, Price, " & _
                            " recDirty, recEnable, recAddUser, recUser ) " & _
                            " Values ('" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strInvPODtlRowID) & "', " & _
                            " '" & Trim(ds.Tables(0).Rows(intLoop).Item("SizeID")) & "', " & _
                            " " & ds.Tables(0).Rows(intLoop).Item("ShippedQty") & ", " & _
                            " " & IIf(ds.Tables(0).Rows(intLoop).Item("Price") > 0, ds.Tables(0).Rows(intLoop).Item("Price"), "null") & ", " & _
                            " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
                    intShippedQty += ds.Tables(0).Rows(intLoop).Item("ShippedQty")
                    dblItemValue += (ds.Tables(0).Rows(intLoop).Item("ShippedQty") * IIf(ds.Tables(0).Rows(intLoop).Item("Price") > 0, ds.Tables(0).Rows(intLoop).Item("Price"), dblItemPrice))
                End If
            Next
            If intShippedQty > 0 Then
                dblAvgPrice = dblItemValue / intShippedQty
            End If
            Qry = " Update InvoicePODtl set ShippedQty = " & intShippedQty & ", " & _
                " AvgPrice = " & IIf(dblAvgPrice > 0 And dblAvgPrice <> dblItemPrice, dblAvgPrice, "null") & ", " & _
                " NetValue = " & dblItemValue & " " & _
                " Where pRowID =  '" & Trim(strInvPODtlRowID) & "' "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then Return False
            Return True
        End Function
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InvoiceAddEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------


            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('INVOICEADDENTRY', InvoiceAddEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            


            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

    End Class


End Namespace
