Namespace BuyerEaseBH

    Partial Class BuyerPoHelp
        Inherits System.Web.UI.Page

        Public intPageSize, intDtFormat, intHelpID, intproductsel, intsearch, intProdFabType As Integer

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public ItemTable As DataTable

        Public HelpIdField, HelpTextfield, strOptionID, strpRowID, ItemCode, strCallingRef As String
        Public FieldIndex, intPoType, strStatus, strsearchparam() As Integer
        Public blnCanAdd, blnCanEdit As Boolean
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
            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            strCallingRef = Trim(Request("CallingRef"))

            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            '            intproductsel = cboproduct.SelectedIndex
            intsearch = Val(Request("cbosearch"))

            If Not Page.IsPostBack Then
                fillComboValue()
                cboPoType_SelectedIndexChanged(sender, e)
            End If
            Me.Title = "Buyer Po Help"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub fillComboValue()

            FrontObject.Add2DropDown(cboPoType, "Temporary PO", "1")
            FrontObject.Add2DropDown(cboPoType, "Buyer PO", "2")
            'FrontObject.Add2DropDown(cboPoType, "New PO", "3")

            FrontObject.Add2DropDown(cboStatus, "In-Progress", "0")
            FrontObject.Add2DropDown(cboStatus, "Cancel", "50")
            FrontObject.Add2DropDown(cboStatus, "Close", "65")
        End Sub
        Protected Sub cboPoType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboPoType.SelectedIndexChanged
            FillPageCombo()
            Btnlookup_ServerClick(sender, e)
        End Sub
        Protected Sub cboStatus_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboStatus.SelectedIndexChanged
            FillPageCombo()
            Btnlookup_ServerClick(sender, e)
        End Sub
        Private Sub FillPageCombo()
            Dim intLoop, intCount, intPage, intPageNo As Integer
            Dim strCboText, strText, strCboValue, strKey As String
            Dim DtMatPg As DataTable
            Dim litem As ListItem

            DtMatPg = FillBuyerDetails()

            Cbopage.Items.Clear()
            intCount = 0 : intPage = 0 : intPageNo = 0 : strKey = "" : strText = "" : strCboValue = "" : strCboText = ""

            For intLoop = 0 To DtMatPg.Rows.Count - 1
                strKey = DtMatPg.Rows(intLoop).Item("pRowID")
                strText = Trim(DtMatPg.Rows(intLoop).Item("IIPoNo"))

                strCboValue = strCboValue & IIf(Trim(strCboValue) = "", "", ", ") _
                    & "'" & strKey & "'"
                intCount = intCount + 1

                If strKey = strpRowID Then
                    intPageNo = intPage
                End If
                If intCount = 1 Then
                    strCboText = (intPage + 1) & " [" & strText
                End If

                If intCount = intPageSize Then
                    litem = New ListItem()
                    If strText = strCboText Then
                        litem.Text = (intPage + 1) & " [" & strCboText & "]"
                    Else
                        litem.Text = (intPage + 1) & " [" & strCboText & " - " & strText & "]"
                    End If
                    litem.Value = " POHdr.pRowID  in (" & strCboValue & ")"
                    Cbopage.Items.Add(litem)
                    intPage = intPage + 1
                    intCount = 0 : strCboValue = ""
                End If
            Next
            If intCount >= 1 Then
                litem = New ListItem()
                If strText = strCboText Then
                    litem.Text = (intPage + 1) & " [" & strCboText & "]"
                Else
                    litem.Text = (intPage + 1) & " [" & strCboText & " - " & strText & "]"
                End If
                litem.Value = " POHdr.pRowID in (" & strCboValue & ")"
                Cbopage.Items.Add(litem)
            End If

            If Cbopage.Items.Count > 0 Then
                Cbopage.SelectedIndex = intPageNo
            End If

            Lblpageno.Visible = Cbopage.Items.Count > 1
            Cbopage.Visible = Cbopage.Items.Count > 1
            Btnlookup.Visible = Cbopage.Items.Count > 1
            Btndecr.Visible = Cbopage.Items.Count > 1 And Cbopage.SelectedIndex > 0
            BtnIncr.Visible = Cbopage.Items.Count > 1 And Cbopage.SelectedIndex < Cbopage.Items.Count - 1
        End Sub

        Private Sub Btndecr_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Btndecr.ServerClick
            If Cbopage.SelectedIndex > 0 Then
                Cbopage.SelectedIndex = Cbopage.SelectedIndex - 1
            End If
            Btnlookup_ServerClick(sender, e)
        End Sub

        Private Sub BtnIncr_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnIncr.ServerClick
            If Cbopage.SelectedIndex < Cbopage.Items.Count - 1 Then
                Cbopage.SelectedIndex = Cbopage.SelectedIndex + 1
            End If
            Btnlookup_ServerClick(sender, e)
        End Sub

        Private Sub Btnlookup_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Btnlookup.ServerClick
            Btndecr.Visible = Cbopage.SelectedIndex > 0
            BtnIncr.Visible = Cbopage.SelectedIndex < Cbopage.Items.Count - 1
            If Cbopage.Items.Count > 0 Then
                ItemTable = FillBuyerDetails(Cbopage.SelectedItem.Value)
            End If
        End Sub
        Private Sub Btngo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Btngo.ServerClick
            FillPageCombo()
            Btnlookup_ServerClick(sender, e)
        End Sub
        Private Function FillBuyerDetails(Optional ByVal StrColRange As String = "") As DataTable
            Dim Dataset As New DataSet()
            Dim strQry, strSearch, strSearchString As String

            intPoType = cboPoType.SelectedItem.Value
            strStatus = cboStatus.SelectedItem.Value

            strSearchString = ""
            strSearch = Replace(TxtSearch.Value, "'", "''")
            If Trim(strSearch) <> "" Then
                strSearchString = " (POHdr.BuyerPoNo like '" & Trim(strSearch) & "%' " & _
                  " Or POHdr.IIPONO like '" & Trim(strSearch) & "%' " & _
                  " Or POHdr.pRowID like '" & Trim(strSearch) & "%' " & _
                  " Or POHdr.pRowID like '" & FrontObject.PadZeros(Trim(strSearch), 3) & "%' " & _
                  " Or Team.TeamDescr like '" & Trim(strSearch) & "%' " & _
                  " Or umMR.UserName  like '" & Trim(strSearch) & "%' " & _
                  " Or GenC.MainDescr like '" & Trim(strSearch) & "%' " & _
                  " Or GenP.MainDescr like '" & Trim(strSearch) & "%' " & _
                  " Or AssoAddS.DisplayName like '" & Trim(strSearch) & "%')  "
            End If
            strQry = " Select POHdr.pRowID, ISNULL(POHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.VendorID,'') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " POHdr.IIPoNo, ReciptDate, POHdr.BuyerPoNo, POHdr.BuyerPoDt, POHdr.Status, " & _
                " ISNULL(Team.TeamDescr,'') as TeamDescr, " & _
                " ISNULL(umMR.UserName,'') as MR, " & _
                " ISNULL(GenC.MainDescr,'') as CurrencyDescr, " & _
                " ISNULL(GenP.MainDescr,'') as PriceTermDescr,  " & _
                " IsNull(AssoAddS.DisplayName,'') as ShipToDescr, " & _
                " Max(PoItem.DeliveryDt) As DeliveryDate, Max(PoItem.ConfirmDelDT) As ConfirmDate, " & _
                " Max(PoItem.ExFactory) As ExFactory " & _
                " From pohdr" & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Left Join poitemhdr PoItem On PoItem.PoID = POHdr.pRowID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join SubTeamHdr th on th.pRowID = POHdr.MRTeam  " & _
                " Left Join UserMaster umMR on umMR.pUserID = th.HeadUserID " & _
                " Left Join GenMst GenC On GenC.pGenRowID = POHdr.CurrencyID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = POHdr.PriceTermID  " & _
                " Left Join AssoAddress AssoAddS On AssoAddS.pRowID = POHdr.ShipTo " & _
                " Where POHdr.recEnable = 1  " & _
                "       /* And POHdr.CustomerID = 'DEL0000007' And VendorID = 'DEL0000006'*/ "

            If Trim(strSearchString) <> "" Then strQry &= " And " & strSearchString & ""

            If intPoType = 1 Then
                strQry = strQry & " And POHdr.BuyerPoNo = '' "
            ElseIf intPoType = 2 Then
                strQry = strQry & " And POHdr.BuyerPoNo <> '' "
            End If

            If strStatus = "0" Then
                strQry = strQry & " And POHdr.Status = '00' "
            ElseIf strStatus = "50" Then
                strQry = strQry & " And POHdr.Status = '50' "
            ElseIf strStatus = "65" Then
                strQry = strQry & " And POHdr.Status = '65' "
            End If
            If StrColRange <> "" Then strQry = strQry & " And " & StrColRange

            strQry = strQry & " Group By POHdr.pRowID, POHdr.CustomerID, Cust.DisplayName, POHdr.VendorID, " & _
              " Ven.DisplayName,POHdr.IIPoNo, ReciptDate, POHdr.Status, POHdr.BuyerPoNo, " & _
              " POHdr.BuyerPoDt,Team.TeamDescr, umMR.UserName,GenC.MainDescr," & _
              " GenP.MainDescr,POHdr.ShipTo, AssoAddS.DisplayName, " & _
              " PoItem.DeliveryDt,PoItem.ConfirmDelDT,PoItem.ExFactory "

            Dataset = CommonFxn.GetData(strQry)
            FillBuyerDetails = Dataset.Tables(0)
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")


            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('BUYERPOHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace
