'Pooja [24-Oct-2006]
'Added a new form  for Opening Sample Help from POEntry
Namespace BuyerEaseBH

    Partial Class SampleRequestItemHelp
        Inherits System.Web.UI.Page

        Protected WithEvents cboSearchFld As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public DtMaterial As DataTable

        Public strStatusID, strItemID, strFrmState, strCallingRef, strOptionID, _
        HelpIdField, HelpTextfield, strParam, strItemType, strCustID, strVendorID, strPOID, strColorID, strColorDescr, sItemID As String
        Public intPageSize, intSelectedPage, intTotalPages, intDtFormat, intCloseMe, intIsColor, intIsSize, intType, FieldIndex, intproductsel As Integer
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
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            sItemID = Trim(Request("ItemID"))
            strCustID = Trim(Request("CustID"))
            strVendorID = Trim(Request("VRID"))
            strPOID = Trim(Request("POID"))
            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            strColorID = Trim(Request("hdColorID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.GLogin)
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            strValue = "[ALL]~|Open~00|Approved~20|Cancel~65|Archieved~50"
            arr = strValue.Split("|")

            If intIsColor > 0 And Trim(strColorID) = "" Then
                If Not FrontObject.SaveGenDef("010", "Color", strColorDescr, strColorID) Then Exit Sub
            End If

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then
                For intLoop = 0 To arr.Length - 1
                    arr1 = arr(intLoop).Split("~")
                    FrontObject.Add2DropDown(cboStatus, arr1(0), arr1(1))
                Next
            End If
            FillDetail()
            intCloseMe = 0
            Me.Title = "Product Details Help"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As Boolean
            FillDetail = False
            Dim strQry, strSearch As String

            strQry = "" : strSearch = ""

            strStatusID = cboStatus.SelectedItem.Value

            ' -- Load Sample Request Item(s) -------------------------------

            strSearch = Trim(txtSearch.Value)
            If strOptionID = "301008000" Then
                strQry = " Select SmplR.pRowID, SmplR.Status, " & _
                            " ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(SmplR.SizeID, '') As SizeID, " & _
                            " ISNULL(SmplR.CustRefNo,'') As CustRefNo, ISNULL(SmplR.VenRefNo,'') As VenRefNo, " & _
                            " ISNULL(SmplR.ItemDescr,'') As ItemDescr, ISNULL(ItemMst.ItemNo,'') As ItemNo, " & _
                            " SmplR.RecEnable " & _
                            " From SampleRqstHdr SmplR " & _
                            " Inner Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                            " Where 1=1 " & _
                            IIf(Trim(strCustID) <> "", "AND SmplR.CustomerID = '" & Trim(strCustID) & "' ", "") & _
                            IIf(Trim(strVendorID) <> "", " And SmplR.VendorID = '" & Trim(strVendorID) & "' ", "") & _
                            IIf(Trim(strPOID) <> "", " And (SmplR.pRowID Not In (Select Hdr.SampleRequestID " & _
                            "                           From Product_OfferDtl Hdr " & _
                            "                           Where Hdr.OfferHdrID = '" & Trim(strPOID) & "' " & _
                            "                           And Hdr.SampleRequestID Is Not NULL)) ", "")

                If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "

                If Trim(strStatusID) <> "" Then strQry &= " And SmplR.Status = '" & Trim(strStatusID) & "' "

                If Trim(strProcRange) <> "" Then strQry &= " And SmplR.pRowID in (" & strProcRange & ") "

                If strSearch <> "" Then
                    strQry &= " And ( SmplR.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.CustRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.VenRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or ItemMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                        " Or SmplR.pRowID Like '%" & Replace(FrontObject.PadZeros(strSearch, 3), "'", "''") & "%' " & _
                        " ) "
                End If
                strQry &= " Order By SmplR.pRowID "
            ElseIf strOptionID = "301006000" Then
                strQry = " Select SmplR.pRowID, SmplR.Status, " & _
                   " ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(SmplR.SizeID, '') As SizeID, " & _
                   " ISNULL(SmplR.CustRefNo,'') As CustRefNo, ISNULL(SmplR.VenRefNo,'') As VenRefNo, " & _
                   " ISNULL(SmplR.ItemDescr,'') As ItemDescr, ISNULL(ItemMst.ItemNo,'') As ItemNo, " & _
                   " SmplR.RecEnable " & _
                   " From SampleRqstHdr SmplR " & _
                   " Inner Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                   ""
                ' -- Filter History Out --------------------------------------------
                strQry &= " WHERE SmplR.pRowID in (Select Top 1 s1.pRowID " & _
                    "               From SampleRqstHdr s1 " & _
                    "               Where s1.CustomerID = SmplR.CustomerID And s1.VendorID = SmplR.VendorID " & _
                    "                   And s1.ItemID = SmplR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SmplR.ColorID,'') " & _
                    "               Order by s1.Status Asc, s1.pRowID Desc ) "
                ' -- End - Filter History Out --------------------------------------
                strQry &= IIf(Trim(strPOID) <> "", " And SmplR.pRowID <> '" & Trim(strPOID) & "' ", "")
                If Trim(sItemID) <> "" Then strQry &= " And SmplR.ItemID = '" & Trim(sItemID) & "' "
                strQry &= " AND SmplR.pRowID in  (Select SRID From SampleCostSheet) "

                If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "

                If Trim(strStatusID) <> "" Then strQry &= " And SmplR.Status = '" & Trim(strStatusID) & "' "

                If strSearch <> "" Then
                    strQry &= " And ( SmplR.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.CustRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.VenRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or ItemMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                        " Or SmplR.pRowID Like '%" & Replace(FrontObject.PadZeros(strSearch, 3), "'", "''") & "%' " & _
                        " ) "
                End If
                strQry &= " Order By SmplR.pRowID "

            ElseIf strOptionID = "302031000" Then
                strQry = " Select SmplR.pRowID, SmplR.Status, " & _
                   " ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(SmplR.SizeID, '') As SizeID, " & _
                   " ISNULL(SmplR.CustRefNo,'') As CustRefNo, ISNULL(SmplR.VenRefNo,'') As VenRefNo, " & _
                   " ISNULL(SmplR.ItemDescr,'') As ItemDescr, ISNULL(ItemMst.ItemNo,'') As ItemNo, " & _
                   " SmplR.RecEnable " & _
                   " From SampleRqstHdr SmplR " & _
                   " Inner Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                   ""
                ' -- Filter History Out --------------------------------------------
                strQry &= " WHERE SmplR.pRowID in (Select Top 1 s1.pRowID " & _
                    "               From SampleRqstHdr s1 " & _
                    "               Where s1.CustomerID = SmplR.CustomerID And s1.VendorID = SmplR.VendorID " & _
                    "                   And s1.ItemID = SmplR.ItemID And ISNULL(s1.ColorID,'') = ISNULL(SmplR.ColorID,'') " & _
                    "               Order by s1.Status Asc, s1.pRowID Desc ) "
                ' -- End - Filter History Out --------------------------------------
                strQry &= IIf(Trim(strPOID) <> "", " And SmplR.pRowID <> '" & Trim(strPOID) & "' ", "")
                If Trim(sItemID) <> "" Then strQry &= " And SmplR.ItemID = '" & Trim(sItemID) & "' "
                strQry &= " AND SmplR.pRowID in  (Select SRID From SampleCostSheet) "

                If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "

                If Trim(strStatusID) <> "" Then strQry &= " And SmplR.Status = '" & Trim(strStatusID) & "' "

                If strSearch <> "" Then
                    strQry &= " And ( SmplR.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.CustRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.VenRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or ItemMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                        " Or SmplR.pRowID Like '%" & Replace(FrontObject.PadZeros(strSearch, 3), "'", "''") & "%' " & _
                        " ) "
                End If
                strQry &= " Order By SmplR.pRowID "
            Else
                strQry = " Select SmplR.pRowID, SmplR.Status, " & _
                    " ISNULL(SmplR.ColorID,'') As ColorID, ISNULL(SmplR.SizeID, '') As SizeID, " & _
                    " ISNULL(SmplR.CustRefNo,'') As CustRefNo, ISNULL(SmplR.VenRefNo,'') As VenRefNo, " & _
                    " ISNULL(SmplR.ItemDescr,'') As ItemDescr, ISNULL(ItemMst.ItemNo,'') As ItemNo, " & _
                    " SmplR.RecEnable " & _
                    " From SampleRqstHdr SmplR " & _
                    " Inner Join ItemMst ItemMst On ItemMst.pRowID = SmplR.ItemID " & _
                    " Where SmplR.CustomerID = '" & Trim(strCustID) & "' " & _
                    " And SmplR.VendorID = '" & Trim(strVendorID) & "' " & _
                    " And (SmplR.pRowID Not In (Select Hdr.SRID " & _
                    "                           From POItemHdr Hdr " & _
                    "                           Where Hdr.POID = '" & Trim(strPOID) & "' " & _
                    "                           And Hdr.SRID Is Not NULL)) "

                If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "

                If Trim(strStatusID) <> "" Then strQry &= " And SmplR.Status = '" & Trim(strStatusID) & "' "

                If Trim(strProcRange) <> "" Then strQry &= " And SmplR.pRowID in (" & strProcRange & ") "

                If strSearch <> "" Then
                    strQry &= " And ( SmplR.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.CustRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or SmplR.VenRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or ItemMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                        " Or SmplR.pRowID Like '%" & Replace(FrontObject.PadZeros(strSearch, 3), "'", "''") & "%' " & _
                        " ) "
                End If
                strQry &= " Order By SmplR.pRowID "
            End If

            DataSet = CommonFxn.GetData(strQry)
            DtMaterial = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DtMaterial.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------
            Return True
        End Function
        Public Sub FillGrid()
            Dim intLoop, intStartRow As Integer
            Dim strAnchorString As String

            If IsNothing(DtMaterial) Then Exit Sub

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")

            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>SR No.</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item</br>Code</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer</br>Reference</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Vendor</br>Reference</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall  BorderBottomWhite'>Sample</br>Description</TD>")

            Response.Write("</TR>")

            intStartRow = (intSelectedPage * intPageSize)
            For intLoop = intStartRow To DtMaterial.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strParam = ""
                strParam = Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "|" & DtMaterial.Rows(intLoop).Item("ItemNo") _
                        & "~" & Replace(Replace(Replace(Replace(Replace(DtMaterial.Rows(intLoop).Item("ItemDescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                        & "~1~" & DtMaterial.Rows(intLoop).Item("pRowID") _
                        & "~" & DtMaterial.Rows(intLoop).Item("CustRefNo") _
                        & "~" & DtMaterial.Rows(intLoop).Item("VenRefNo")

                strAnchorString = "javascript:selectme(" & Chr(34) & DtMaterial.Rows(intLoop).Item("pRowID") _
                    & Chr(34) & "," _
                    & Chr(34) & strParam & Chr(34) & ")"

                ' SR No. 
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("pRowID"), 3) & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' Item Code
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Trim(DtMaterial.Rows(intLoop).Item("ItemNo")), "'", "&#39;") & "&nbsp;</a>")
                Else
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo"), 2), "'", "&#39;") & "&nbsp;</a>")
                End If
                Response.Write("&nbsp;</TD>")

                ' Customer Ref.
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(DtMaterial.Rows(intLoop).Item("CustRefNo"), "'", "&#39;") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' Vendor Ref.
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(DtMaterial.Rows(intLoop).Item("VenRefNo"), "'", "&#39;") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' Sample Description
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Replace(DtMaterial.Rows(intLoop).Item("ItemDescr"), Chr(10), ""), Chr(13), "<br>") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                Response.Write("</TR>")

                intIncr += 1

            Next
            Response.Write("<TR><TD colspan='6'  class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub
#End Region

#Region " Server Click "
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cboStatus.SelectedIndexChanged, BtnSearchGo.ServerClick
            intSelectedPage = 0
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
            sbScript.Append(" InitJS('SAMPLEREQUESTITEMHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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