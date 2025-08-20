Namespace BuyerEaseBH

    Partial Class MaterialStkMonitering
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet As New DataSet
        Public dtPoHdr, dtPODtl, dtStkDtl As DataTable

        Public strOptionID, strPOID, StrItemHdrID, strParamText, strParamString, arrParamString(), strCaptionConfigPrefix, strValue As String
        Public intPageSize, intDtFormat, intShipperMode, intSelectedPage, intTotalPages As Integer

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
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOID = Trim(Request("POID"))
            StrItemHdrID = Trim(Request("ItemHdrID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)



            If Not GetHeader() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------
            dtPODtl = FillDetail()
            Me.Title = "PO Item Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Load Invoice Header "
        Private Function GetHeader() As Boolean
            Dim strQry As String
            Dim drTemp As DataRow

            ' -------- Load Header ---------------------------------------------
            strQry = " Select Distinct Po.ProwID,Isnull(Po.BuyerPONo,'') as PONO,Isnull(Po.IIPoNO,'') as TempPO," & _
                     " Isnull(Po.BuyerPODt,ReciptDate) as PODate,Isnull(PO.CustomerID,'') as CustomerID, " & _
                     " Isnull(Cus.DisplayName,'') as Customer,Isnull(po.VendorID,'') as VendorID,Isnull(Ven.DisplayName,'') Vendor from PoHdr Po " & _
                     " Inner Join PoItemHdr PIHdr on PIHdr.POID=Po.pRowID " & _
                     " Left JOin Assoheader Cus on Cus.AssociateTypeID='01' and  Cus.pRowID=Po.CustomerID " & _
                     " Left Join Assoheader Ven on Ven.AssociateTypeID='02' and Ven.pRowId=Po.VendorID " & _
                     " where (Po.pRowID='" & IIf(IsNothing(strPOID), "", Trim(strPOID)) & "' Or PIHdr.pRowId='" & IIf(IsNothing(StrItemHdrID), "", Trim(StrItemHdrID)) & "') "

            DataSet = CommonFxn.GetData(strQry)
            dtPoHdr = DataSet.Tables(0)
            If IsNothing(dtPoHdr) Then Return False
            ' ------------------------------------------------------------------

            ' -------- Load Dummy Invoice Header -------------------------------
            If dtPoHdr.Rows.Count < 1 Then
                drTemp = dtPoHdr.NewRow()
                drTemp("ProwID") = "" : drTemp("PONO") = "" : drTemp("TempPO") = ""
                drTemp("PODate") = Date.Now
                drTemp("CustomerID") = "" : drTemp("Customer") = ""
                drTemp("VendorID") = "" : drTemp("Vendor") = ""

                dtPoHdr.Rows.Add(drTemp)
            End If
            ' ------------------------------------------------------------------

            Return True
        End Function
#End Region

#Region " Load & Display PO Data "
        Private Function FillDetail() As DataTable
            Dim strQry As String


            ' ------------------------------------------------------------

            ' ------------Load PO Item details----------------------------
            strQry = " Select PIHdr.POID,PIHdr.pRowID as ItemHdrID,Isnull(PIHdr.ItemID,'') As ItemID, " & _
                     " Isnull(PIHdr.CustomerItemDescr,Isnull(PIHdr.ItemNo,Isnull(iMst.ItemNo,'')))  as ItemRef, " & _
                     " Isnull(PIHdr.Qty,0) as OrderQty from PoItemHdr PIHdr " & _
                     " Inner Join ItemMst iMst on iMst.pRowID=PIHdr.ItemID " & _
                     " Where (PIHdr.POID='" & IIf(IsNothing(strPOID), "", Trim(strPOID)) & "' Or PIHdr.pRowID='" & IIf(IsNothing(StrItemHdrID), "", Trim(StrItemHdrID)) & "') "

            ' ------------------------------------------------------------------
            '==================== Quick Search ============================================================
            'If Trim(txtSearch.Value) <> "" Then
            '    strQry &= " And ( PIHdr.CustomerItemDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
            '        " Or PIHdr.ItemNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
            '        " Or iMst.ItemNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
            '        " ) "
            'End If
            ' ------------------------------------------------------------------
            strQry &= " Order By PIHdr.POID,PIHdr.pRowID  "
            ' --------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            FillDetail = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function
        Public Sub FillGrid()

            Dim strParam, strLastIHdrID, strPORef, strItemRef, strTooltip, strValue, strQry As String


            If IsNothing(dtPODtl) Then Exit Sub

            strParam = "" : strLastIHdrID = ""


            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")
            Response.Write("<TD colspan='2' valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item<br />Descr.</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Order<br />Quantity</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>ExFactory<br />Date</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Del.<br />Date</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Material<br />Descr.</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Required<br />Quantity</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Stock<br />In<br />Hand</TD>")
            Response.Write("</TR>")

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtPODtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strQry = " Select Distinct PIHdr.POID,PIHdr.pRowID as ItemHdrID,Isnull(PIHdr.ItemID,'') As ItemID," & _
                         " Isnull(PIHdr.Qty,0) as OrderQty, " & _
                         " ItemRef=(Case when Isnull(PIHdr.CustomerItemDescr,'')<>'' then PIHdr.CustomerItemDescr when  Isnull(PIHdr.ItemNo,'')<>'' Then PIHdr.ItemNo when Isnull(iMst.ItemNo,'')<>'' Then iMst.ItemNo  else iMst.pRowID End ), " & _
                         " Isnull(PIHdr.DeliveryDt,ETD) as DeliveryDt,PIHdr.ExFactory , " & _
                         " Isnull(mMst.pRowID,'') as MaterialID,Isnull(mMst.ItemDescr,'Cast Sheet Missing') as Material, " & _
                         " RequiredQty=(Isnull(PIHdr.Qty,0)*Isnull(ICS.BaseConsumption,0)), " & _
                         " StkInHand=Isnull((Select Sum(StockQty) from StockDetail where ItemID=ICS.MaterialID),0),PIHdr.Status " & _
                         " from PoItemHdr PIHdr " & _
                         " Inner Join ItemMst iMst on iMst.pRowID=PIHdr.ItemID " & _
                         " Left Join ItemCostSheet ICS on ICS.ItemId=iMst.pRowID and ICS.ComponentType=1 " & _
                         " Left JOin vwMaterialMst mMst on mMst.pRowId=ICS.MaterialID " & _
                         " Where 1=1 and PIHdr.pRowID='" & Trim(dtPODtl.Rows(j).Item("ItemHdrID")) & "' "

                '==================== Quick Search ============================================================
                If Trim(txtSearch.Value) <> "" Then
                    strQry &= " And ( PIHdr.CustomerItemDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " Or PIHdr.ItemNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " Or iMst.ItemNo like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " Or mMst.ItemDescr like '%" & Replace(Trim(txtSearch.Value), "'", "''") & "%' " & _
                        " ) "
                End If
                ' ------------------------------------------------------------------
                strQry &= " Order By PIHdr.pRowID "
                DataSet = CommonFxn.GetData(strQry)
                dtStkDtl = DataSet.Tables(0)

                ''strParam = "" : strLastIHdrID = ""

                For i = 0 To dtStkDtl.Rows.Count - 1
                    If dtStkDtl.Rows.Count < 1 Then Continue For

                    Response.Write("<tr>")

                    ' item Status Icon

                    strValue = IIf(dtStkDtl.Rows(i).Item("Status") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                                       IIf(dtStkDtl.Rows(i).Item("Status") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                                           IIf(dtStkDtl.Rows(i).Item("Status") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HandIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderBottom'>")
                    If strLastIHdrID <> dtStkDtl.Rows(i).Item("ItemHdrID") Then
                        Response.Write("<img src='" & strValue & "' />")
                    Else
                        Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                    ' ---====================Item Dtl =================================================
                    ' ------ Build PO Ref -----------------------
                    strPORef = Trim(dtStkDtl.Rows(i).Item("ItemRef"))

                    ' Item Descr
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderRight BorderBottom'>")
                    If strLastIHdrID <> dtStkDtl.Rows(i).Item("ItemHdrID") Then

                        Response.Write("<a class='AncHomePage'  href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("POID") & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("ItemHdrID") & Chr(34) & ")'>")
                        Response.Write(strPORef & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Order Qty
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderRight BorderBottom'>")
                    If strLastIHdrID <> dtStkDtl.Rows(i).Item("ItemHdrID") Then
                        Response.Write("<a class='AncHomePage'  href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("POID") & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("ItemHdrID") & Chr(34) & ")'>")
                        Response.Write(Format(dtStkDtl.Rows(i).Item("OrderQty"), "##,##0.####") & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")

                    ' Ex Factory Date
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderRight BorderBottom'>")
                    If strLastIHdrID <> dtStkDtl.Rows(i).Item("ItemHdrID") Then
                        Response.Write("<a class='AncHomePage'  href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("POID") & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("ItemHdrID") & Chr(34) & ")'>")
                        Response.Write(CommonFxn.DateCheck.DateToString(dtStkDtl.Rows(i).Item("ExFactory"), intDtFormat, True) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")
                    ' Delivery Date
                    Response.Write("<td " & strTooltip & " align=left valign=top  class='BorderRight BorderBottom'>")
                    If strLastIHdrID <> dtStkDtl.Rows(i).Item("ItemHdrID") Then
                        Response.Write("<a class='AncHomePage'  href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("POID") & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("ItemHdrID") & Chr(34) & ")'>")
                        Response.Write(CommonFxn.DateCheck.DateToString(dtStkDtl.Rows(i).Item("DeliveryDt"), intDtFormat, True) & "</a>")
                    End If
                    Response.Write("&nbsp;</td>")
                    '===================== PO Item Dtl ===============================================

                    '========================== Material Detail ================================================


                    strItemRef = ""

                    strItemRef &= Trim(dtStkDtl.Rows(i).Item("Material"))
                    strItemRef = Replace(strItemRef, "'", "&#039;")
                    ' -------------------------------------------

                    ' Material Descr
                    'Response.Write("<td " & strTooltip & " class='BorderRight BorderBottom questext2' align=left valign=top>")
                    'Response.Write("<a class='AncHomePage' href='javascript:CallForm(" & Chr(34) & "POI" & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("ItemHdrID") & Chr(34) & ", " & Chr(34) & dtStkDtl.Rows(i).Item("ItemHdrID") & Chr(34) & ")'>")
                    'Response.Write(strItemRef & "</a>&nbsp;</td>")
                    Response.Write("<td class='BorderRight BorderBottom questext2' align=left valign=top>" & strItemRef & "&nbsp;</TD>")
                    ' Required Qty
                    Response.Write("<td class='BorderRight BorderBottom questext2' align='right' valign=top>" & Format(dtStkDtl.Rows(i).Item("RequiredQty"), "##,##0.####") & "&nbsp;</TD>")

                    ' Stock In Hand
                    If Val(dtStkDtl.Rows(i).Item("StkInHand")) < Val(dtStkDtl.Rows(i).Item("RequiredQty")) Then
                        Response.Write("<td class='BorderRight BorderBottom questext2 ' align='right' valign=top><font color='red'>" & Format(dtStkDtl.Rows(i).Item("StkInHand"), "##,##0.####") & "</font>&nbsp;</TD>")
                    Else
                        Response.Write("<td class='BorderRight BorderBottom questext2 ' align='right' valign=top>" & Format(dtStkDtl.Rows(i).Item("StkInHand"), "##,##0.####") & "&nbsp;</TD>")
                    End If

                    Response.Write("</TR>")

                    strLastIHdrID = dtStkDtl.Rows(i).Item("ItemHdrID")
                Next
            Next
            Response.Write("<TR><TD colspan='8' class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub

#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('MaterialStkMonitering', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
