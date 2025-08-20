'Ashish [05-Nov-2007]
'Added a new form for Opening AWB/Vessel Help from InvoiceEntry
Namespace BuyerEaseBH

    Partial Class AwblHelp
        Inherits System.Web.UI.Page

        Protected WithEvents cboSearchFld As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public DtMaterial As DataTable

        Public strOptionID, strInvoiceHdrID, strVesselID, strTempQry, _
        strVendorID, strCustomerID, strPortofLoading, strPortofDischarge, strShipVia As String
        Public intPageSize, intDtFormat, intType As Integer
        Public intIncr As Int16
        Dim strValue, arr(), arr1() As String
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

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strInvoiceHdrID = Trim(Request("InvoiceHdrID"))
            strVesselID = Trim(Request("VesselID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.GLogin)
            End If

            intPageSize = CommonFxn.User.UserPreferences.Item("pagesize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Get Customer ID and VendorID -------------------------------
            strTempQry = " Select ISNULL(CustomerID,'') As CustomerID, ISNULL(VendorID,'') As VendorID, " & _
                " ISNULL(PortofLoading,'') As PortofLoading, ISNULL(PortofDischarge,'') As PortofDischarge, " & _
                " ISNULL(ShipVia,'') As ShipVia " & _
                " From InvoiceHdr " & _
                " Where pRowID = '" & Trim(strInvoiceHdrID) & "'"

            DataSet = CommonFxn.GetData(strTempQry)
            strVendorID = Trim(DataSet.Tables(0).Rows(0).Item("VendorID"))
            strCustomerID = Trim(DataSet.Tables(0).Rows(0).Item("CustomerID"))
            strPortofLoading = Trim(DataSet.Tables(0).Rows(0).Item("PortofLoading"))
            strPortofDischarge = Trim(DataSet.Tables(0).Rows(0).Item("PortofDischarge"))
            strShipVia = Trim(DataSet.Tables(0).Rows(0).Item("ShipVia"))
           
            If Not Page.IsPostBack Then
              BtnSearchGo_ServerClick(sender, e)
            End If
            Me.Title = "AWB/Vessel Help"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Sub FillPageCombo()
            Dim intLoop, intCount, intPage, intPageNo As Int16
            Dim strCboText, strText, strCboValue, strKey As String
            Dim DtMatPg As DataTable
            Dim litem As ListItem

            DtMatPg = FillDetail()

            CboPage.Items.Clear()
            intPage = 0 : intCount = 0 : intPageNo = 0 : strKey = "" : strText = "" : strCboValue = "" : strCboText = ""

            For intLoop = 0 To DtMatPg.Rows.Count - 1
                strKey = DtMatPg.Rows(intLoop).Item("VesselpRowID")
                strText = Trim(DtMatPg.Rows(intLoop).Item("Vessel"))


                strCboValue = strCboValue & IIf(Trim(strCboValue) = "", "", ", ") _
                    & "'" & strKey & "'"
                Do While intLoop < DtMatPg.Rows.Count - 1
                    If strKey = DtMatPg.Rows(intLoop + 1).Item("VesselpRowID") Then
                        intLoop += 1
                    Else
                        Exit Do
                    End If
                Loop

                intCount = intCount + 1

                If intCount = 1 Then
                    strCboText = strText
                End If

                If intCount = intPageSize Then
                    litem = New ListItem
                    litem.Text = (intPage + 1) & " [" & strCboText & IIf(strText = strCboText, "", " - " & strText) & "]"
                    litem.Value = strCboValue
                    CboPage.Items.Add(litem)
                    intPage = intPage + 1
                    intCount = 0 : strCboValue = ""
                End If
            Next
            If intCount >= 1 Then
                litem = New ListItem
                litem.Text = (intPage + 1) & " [" & strCboText & IIf(strText = strCboText, "", " - " & strText) & "]"
                litem.Value = strCboValue
                CboPage.Items.Add(litem)
            End If

            If CboPage.Items.Count > 0 Then
                CboPage.SelectedIndex = intPageNo
            End If

            CboPage.Visible = CboPage.Items.Count > 1
            BtnLookup.Visible = CboPage.Items.Count > 1
            Btndecr.Visible = CboPage.Items.Count > 1 And CboPage.SelectedIndex > 0
            BtnIncr.Visible = CboPage.Items.Count > 1 And CboPage.SelectedIndex < CboPage.Items.Count - 1
        End Sub
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strSearch As String
            strQry = "" : strSearch = ""

            strSearch = Trim(txtSearch.Value)

            strQry = " Select * From (Select vHdr.pRowID as VesselpRowID, " & _
                "           vHdr.VesselDescr as Vessel, vHdr.ActETD, " & _
                "           AWBDtl.pRowID as AWBpRowID, AWBDtl.AWBNo, AWBDtl.AWBDate, " & _
                "           AWBDtl.HAWBNo, 2 as Flag " & _
                "           From VesselHeader vHdr " & _
                "           Inner Join VesselAWBDtl AWBDtl On AWBDtl.VesselHdrID = vHdr.pRowID " & _
                "           Where AWBDtl.CustomerID = '" & Trim(strCustomerID) & "' " & _
                "           And AWBDtl.VendorID = '" & Trim(strVendorID) & "' " & _
                "           And vHdr.PortLoadingID = '" & Trim(strPortofLoading) & "' " & _
                "           And vHdr.PortDischargeID = '" & Trim(strPortofDischarge) & "' " & _
                "           And vHdr.ShipViaID = '" & Trim(strShipVia) & "' " & _
                "           And vHdr.ActETD is null " & _
                "                   UNION                               " & _
                "           Select vHdr.pRowID as VesselpRowID, vHdr.VesselDescr as Vessel, " & _
                "           vHdr.ActETD, '' as AWBpRowID, 'New AWB...' As AWBNo, " & _
                "           Null as AWBDate, '' As HAWBNo, 1 As Flag " & _
                "           From VesselHeader vHdr " & _
                "           Where vHdr.ActETD Is null " & _
                "           And vHdr.PortLoadingID = '" & Trim(strPortofLoading) & "' " & _
                "           And vHdr.PortDischargeID = '" & Trim(strPortofDischarge) & "' " & _
                "           And vHdr.ShipViaID = '" & Trim(strShipVia) & "' " & _
                "   ) tbl " & _
                " Where 1=1 "
            If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2"


            If Trim(strProcRange) <> "" Then strQry &= "And tbl.VesselpRowID in (" & strProcRange & ") "

            If strSearch <> "" Then
                strQry &= " And ( tbl.Vessel Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                    " Or tbl.AWBNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                    " Or tbl.HAWBNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                    " )  "
            End If
            strQry &= "Order By tbl.Flag desc, tbl.AWBNo, tbl.Vessel "

            DataSet = CommonFxn.GetData(strQry)
            FillDetail = DataSet.Tables(0)

        End Function
        Public Sub FillGrid()
            Dim intLoop As Integer
            Dim strAnchorString As String

            If IsNothing(DtMaterial) Then Exit Sub

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")

            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>AWBNo.</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>HAWBNo.</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>AWBDate</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Vessel Name</TD>")
            
            Response.Write("</TR>")

            For intLoop = 0 To DtMaterial.Rows.Count - 1
               
                strAnchorString = "javascript:selectme(" & Chr(34) & Trim(DtMaterial.Rows(intLoop).Item("VesselpRowID")) _
                                 & Chr(34) & "," _
                                 & Chr(34) & Trim(DtMaterial.Rows(intLoop).Item("AWBpRowID")) _
                                 & Chr(34) & ")"
                ' AwbNo. 
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Trim(DtMaterial.Rows(intLoop).Item("AWBNo")), "'", "&#39;") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' HAWBNo. 
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Trim(DtMaterial.Rows(intLoop).Item("HAWBNo")), "'", "&#39;") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' AWB Date
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(DtMaterial.Rows(intLoop).Item("AWBDate"), intDtFormat) & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' Vessel Name. 
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Trim(DtMaterial.Rows(intLoop).Item("Vessel")), "'", "&#39;") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                Response.Write("</TR>")

            Next
            Response.Write("<TR><TD colspan='6'  class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub
#End Region

#Region " Server Click "
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            FillPageCombo()
            BtnLookup_ServerClick(sender, e)
        End Sub

        Private Sub BtnLookup_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnLookup.ServerClick
            Btndecr.Visible = CboPage.SelectedIndex > 0
            BtnIncr.Visible = CboPage.SelectedIndex < CboPage.Items.Count - 1
            If CboPage.Items.Count > 0 Then
                DtMaterial = FillDetail(CboPage.SelectedItem.Value)
            End If
        End Sub

        Private Sub BtnDecr_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Btndecr.ServerClick
            If CboPage.SelectedIndex > 0 Then
                CboPage.SelectedIndex = CboPage.SelectedIndex - 1
            End If
            BtnLookup_ServerClick(sender, e)
        End Sub

        Private Sub BtnIncr_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnIncr.ServerClick
            If CboPage.SelectedIndex < CboPage.Items.Count - 1 Then
                CboPage.SelectedIndex = CboPage.SelectedIndex + 1
            End If
            BtnLookup_ServerClick(sender, e)
        End Sub

        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQuery As String
            Dim strAwbNo, strVesselID As String

            strAwbNo = Request("hdAwbNo")
            If Trim(strAwbNo) <> "" Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    Exit Sub
                End If
                strQuery = " Update InvoiceHdr Set AWBNo='" & Trim(strAwbNo) & "' " & _
                           " Where pRowID = '" & Trim(strInvoiceHdrID) & "' "
                If CommonFxn.ExecuteQuery(strQuery, strInvoiceHdrID, "Updation", "InvoiceHdr") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
                '----------------------------------------
                CommonFxn.ExecuteQuery("Commit Tran")

                Response.Redirect("" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceEntry.aspx?OptionID=" & Trim(strOptionID) & "&mode=2&pRowID=" & Trim(strInvoiceHdrID) & "&Param=", True)
            Else
                strVesselID = Trim(Request("hdVesselID"))
                Response.Redirect("" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/VesselAWBEntry.aspx?OptionID=" & Trim(strOptionID) & "&HdrID=" & Trim(strVesselID) & "&pRowID=&Mode=2&flag=1&CustomerID=" & Trim(strCustomerID) & "&VendorID=" & Trim(strVendorID) & "&InvoiceHdrID=" & Trim(strInvoiceHdrID) & " ", True)
            End If
        End Sub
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
            sbScript.Append(" InitJS('AWBLHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace