Namespace BuyerEaseBH

    Partial Class InvoiceToVessel
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl, dtHdr As DataTable

        Public strOptionID, strInvoiceHdrID, strVesselID, strInvoiceCustomerID, strInvoiceVendorID As String
        Public intDtFormat, intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnIncludeSailedVessel As Boolean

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
            strInvoiceHdrID = Trim(Request("InvoiceHdrID"))
            strVesselID = Trim(Request("VesselID"))
            blnIncludeSailedVessel = Val(Request("chkIncludeSailedVessel")) > 0

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then btnSearchGo_ServerClick(sender, e)
            dtDtl = FillData()

            Me.Title = "Select " & IIf(Trim(strVesselID) <> "", "AWB/BL", "Vessel")

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData() As DataTable
            If Trim(strVesselID) = "" Then
                FillData = FillDataVessel()
            Else
                FillData = FillDataAWB()
            End If

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(FillData.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function
        Public Sub FillGrid()
            If Trim(strVesselID) = "" Then
                FillGridVessel()
            Else
                FillGridAWB()
            End If
        End Sub

#Region " Vessel Help "
        Private Function FillDataVessel() As DataTable
            Dim strSql, strValue As String

            ' ---------------------------------------------------------------------------
            strSql = "Select VH.pRowID, VH.VesselDescr As Vessel_, ISNULL(shLR.UserName,'') as L_R, " & _
                " ISNULL(GMShip.MainDescr,0) as Ship_Via, ISNULL(GMLoad.MainDescr,'') as Port_of_Loading, " & _
                " ISNULL(GMDisc.MainDescr,'') as Port_of_Discharge, " & _
                " VH.ETD, VH.ETA, VH.ActETD, ISNULL(VH.Remarks,'') as Remarks " & _
                " From VesselHeader VH " & _
                " Left join SubTeamHeader shLR On shLR.pRowID = VH.LRTeamID " & _
                " Left join GenMst GMShip On GMShip.GenID = '175' And GMShip.pGenRowID = VH.ShipViaID " & _
                " Left join GenMst GMLoad On GMLoad.GenID = '177' And GMLoad.pGenRowID = VH.PortLoadingID " & _
                " Left join GenMst GMDisc On GMDisc.GenID = '177' And GMDisc.pGenRowID = VH.PortDischargeID " & _
                " Where 1=1 "
            If Not blnIncludeSailedVessel Then strSql &= " And VH.ActETD is null "

            If blnIncludeSailedVessel Then
                strSql &= " And VH.pRowID Not In " & _
                    "(" & _
                    "   Select ISNULL(vAWB.VesselHdrID,'') " & _
                    "   From VesselAwbDtl vAWB " & _
                    "   Inner Join InvoiceHdr iHdr On iHdr.AWBNo = vAWB.pRowID " & _
                    "   Inner Join DNDtl On DNDtl.InvHdrID = iHdr.pRowID " & _
                    "   Inner Join DNHdr On DNHdr.pRowID = DNDtl.DNHdrID " & _
                    ") "
            End If

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)
                strSql &= " And (VH.VesselDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(shLR.UserName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(GMShip.MainDescr,0) Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(GMLoad.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(GMDisc.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or ISNULL(VH.Remarks,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            ' --------------------------------------------------------
            strSql &= " Order By VH.ETD Desc, VH.pRowID Desc "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            FillDataVessel = Dataset.Tables(0)
        End Function
        Public Sub FillGridVessel()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j As Integer
            Dim strAnchor As String

            '----------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BBorderLeftSilver BorderTopSilver Bold XXSmall'>Vessel</td>")
            If blnIncludeSailedVessel Then Response.Write("<td nowrap width=1%' align='center' valign='middle' class='silver BorderTopSilver Bold XXSmall BorderLeftWhite'>Sailed-Out</td>")
            Response.Write("<td nowrap width=1%' align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite'>ETD</td>")
            Response.Write("<td nowrap width=1%' align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite'>ETA</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite'>Ship<br />Via</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite'>Port of<br />Loading</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite'>Port of<br />Discharge</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite'>L R</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite BorderRightSilver'>Remarks</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchor = "javascript:SelectVessel(" & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ")"

                Response.Write("<tr>")

                ' Vessel
                Response.Write("<td align='left' valign='top' class='BorderLeftSilver BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("Vessel_")) & "</a>")
                Response.Write("&nbsp;</td>")

                If blnIncludeSailedVessel Then  ' Sailed-Out
                    Response.Write("<td nowrap width=1%' align='left' valign='top' class='BorderLeft BorderTop XXSmall'>")
                    Response.Write("<a class='questions' style='color:red' href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ActETD"), intDtFormat, True, False) & "</a>")
                    Response.Write("&nbsp;</td>")
                End If

                ' ETD
                Response.Write("<td nowrap align='left' width=1%' valign='top' class='BorderLeft BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ETD"), intDtFormat, True, False) & "</a>")
                Response.Write("&nbsp;</td>")

                ' ETA
                Response.Write("<td nowrap align='left' width=1%' valign='top' class='BorderLeft BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ETA"), intDtFormat, True, False) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Ship Via
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("Ship_Via")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Port of Loading
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("Port_of_Loading")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Port of Discharge
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("Port_of_Discharge")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' L R
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("L_R")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remarks
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderRightSilver BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("Remarks")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next

            Response.Write("<tr><td colspan='" & (8 + IIf(blnIncludeSailedVessel, 1, 0)) & "' class='FourPx BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " AWB / BL Help "
        Private Function FillDataAWB() As DataTable
            Dim strSql, strValue As String

            strInvoiceCustomerID = "" : strInvoiceVendorID = ""
            ' ------ Load Invoice Customer & Vendor -------------------------------------
            strSql = "Select iHdr.CustomerID, iHdr.VendorID " & _
                " From InvoiceHdr iHdr " & _
                " Where iHdr.pRowID = '" & Trim(strInvoiceHdrID) & "' "

            strSql &= "         " & Chr(253) & "            " & _
                " Select pRowID, VesselDescr, ActETD, ETD " & _
                " From VesselHeader Where pRowID = '" & Trim(strVesselID) & "' "
            Dataset = CommonFxn.GetData(strSql)
            If Dataset.Tables(0).Rows.Count < 1 Or Dataset.Tables(1).Rows.Count < 1 Then Return Dataset.Tables(0)
            dtHdr = Dataset.Tables(1)

            strInvoiceCustomerID = Dataset.Tables(0).Rows(0).Item("CustomerID")
            strInvoiceVendorID = Dataset.Tables(0).Rows(0).Item("VendorID")
            ' ---------------------------------------------------------------------------

            ' ------ Load AWB -----------------------------------------------------------
            strSql = "Select vHdr.pRowID as VesselRowID, vHdr.VesselDescr as Vessel_, " & _
                " AWBDtl.pRowID as AWBRowID, AWBDtl.AWBNo, AWBDtl.AWBDate, AWBDtl.HAWBNo " & _
                " From VesselAWBDtl AWBDtl " & _
                " Inner Join VesselHeader vHdr On vHdr.pRowID = AWBDtl.VesselHdrID " & _
                " Where vHdr.pRowID = '" & Trim(strVesselID) & "' " & _
                "   And AWBDtl.CustomerID = '" & Trim(strInvoiceCustomerID) & "' " & _
                "   And AWBDtl.VendorID = '" & Trim(strInvoiceVendorID) & "' "
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And AWBDtl.CustomerID = '" & CommonFxn.User.ContactID & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And AWBDtl.VendorID = '" & CommonFxn.User.ContactID & "' "
            End If

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)
                strSql &= " And (AWBDtl.AWBNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   Or AWBDtl.HAWBNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            ' --------------------------------------------------------
            strSql &= " Order By AWBDtl.pRowID "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            FillDataAWB = Dataset.Tables(0)
        End Function
        Public Sub FillGridAWB()
            If IsNothing(dtHdr) Then Exit Sub
            If dtHdr.Rows.Count < 1 Then Exit Sub

            Dim j As Integer
            Dim strAnchor As String

            ' ====== Vessel Details ==============================================================================================
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr><td colspan='4' class='NinePx BorderBottomSilver'>&nbsp;</td></tr>")
            ' ---------------- Vessel Details ----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderTop Question'>&nbsp;Vessel&nbsp;</td>")
            Response.Write("<td nowrap width='99%' colspan='3' align='left' valign='middle' class='BorderLeft BorderTop BorderRightSilver Question Bold'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("VesselDescr")) & "")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- ETD / Sailed-out --------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderTop Question'>&nbsp;ETD&nbsp;</td>")
            Response.Write("<td nowrap width='49%' align='left' valign='middle' class='BorderLeft BorderTop Question Bold'>")
            Response.Write("" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ETD"), intDtFormat, True) & "&nbsp;")
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeft BorderTop Question'>&nbsp;Sailed-out&nbsp;</td>")
            Response.Write("<td nowrap width='49%' align='left' valign='middle' class='BorderLeft BorderTop BorderRightSilver Question Bold'>")
            Response.Write("<span style='color:red'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ActETD"), intDtFormat, True) & "<span>")
            Response.Write("&nbsp;&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            Response.Write("<tr><td colspan='4' class='NinePx BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            ' ====================================================================================================================

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            '----------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='400Px' border='0' align='center'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderTopSilver BorderLeftSilver Bold XXSmall'>AWB / BL No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite'>House AWB No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderLeftWhite BorderRightSilver'>AWB Date</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchor = "javascript:SelectAWB(" & Chr(34) & Trim(dtDtl.Rows(j).Item("AWBRowID")) & Chr(34) & ")"

                Response.Write("<tr>")
                ' AWB No
                Response.Write("<td align='left' valign='top' class='BorderLeftSilver BorderTop questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("AWBNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' House AWB No
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderTop questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtDtl.Rows(j).Item("HAWBNo")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' AWB Date
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderRightSilver BorderTop questext2'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("AWBDate"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next

            Response.Write("<tr><td colspan='3' class='FourPx BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#End Region

        Protected Sub btnLinkAWB_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnLinkAWB.ServerClick
            Dim intContainerInfo As Integer
            Dim strQuery As String
            Dim strAWBID As String

            strAWBID = Trim(Request("hdAWBID"))
            If Trim(strAWBID) = "" Then Exit Sub


            ' --------- Check Container Info -----------------------------------------------------------
            If Not IsDBNull(dtHdr.Rows(0).Item("ActEtd")) Then
                intContainerInfo = Val(FrontObject.RetrieveInfo("AssoHeader", "pRowID = '" & Trim(strInvoiceCustomerID) & "'", "ContainerInfo"))
            End If
            If intContainerInfo > 0 Then
                strQuery = " Update VesselHeader Set ActEtd=null " & _
                   " Where pRowID = '" & Trim(strVesselID) & "' "
                If CommonFxn.ExecuteQuery(strQuery) < 0 Then Exit Sub
            End If
            ' ------------------------------------------------------------------------------------------

            strQuery = " Update InvoiceHdr Set AWBNo='" & Trim(strAWBID) & "' " & _
               " Where pRowID = '" & Trim(strInvoiceHdrID) & "' "
            If CommonFxn.ExecuteQuery(strQuery) < 0 Then Exit Sub

            Response.Redirect("" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceEntry.aspx?OptionID=301031000&mode=2&pRowID=" & Trim(strInvoiceHdrID) & "&Param=", True)
        End Sub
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
            sbScript.Append(" InitJS('INVOICETOVESSEL', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
