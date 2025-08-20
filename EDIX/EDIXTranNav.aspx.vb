Namespace BuyerEaseBH

    Partial Class EDIXTranNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable
        Public strOptionID, arrStr(), strStartDate, strEndDate As String
        Public strEDITypeID, strEDITypeDs, strProfileID, strProfileDs, strFileLogID As String
        Public intDtFormat, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnEdit As Boolean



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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXTranNav))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strProfileID = Trim(Request("ProfileID"))
            strEDITypeID = Trim(Request("EDIType"))

            'hdDateFrom.Value = IIf(Trim(Request("hdDateFrom2")) <> "", Trim(Request("hdDateFrom2")), IIf(Trim(hdDateFrom.Value) <> "", hdDateFrom.Value, Trim(Request("StartDate"))))
            'hdDateTo.Value = IIf(Trim(Request("hdDateTo2")) <> "", Trim(Request("hdDateTo2")), IIf(Trim(hdDateTo.Value) <> "", hdDateTo.Value, Trim(Request("EndDate"))))


            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------
            If Not Page.IsPostBack Then            
                btnProcess.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to Process.?')")
            End If
            dtDtl = FillData()
            ' --------------------------------------------------------
            Me.Title = "Electronic Data Interchange"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
        End Sub
#End Region
        Private Function FillData() As DataTable
            Dim strQry As String
            FillData = Nothing
            If (Trim(strProfileID) = "" Or Trim(strEDITypeID) = "") Then Exit Function

            If (Trim(strProfileID) = "O") Then
                Select Case Trim(strEDITypeID)
                    Case "PO"
                        FillData = FillData_O_PO()
                    Case "PR"
                        FillData = FillData_O_Prod()
                    Case "SM"
                        FillData = FillData_O_SMS()
                End Select

            ElseIf (Trim(strProfileID) = "V") Then
                Select Case Trim(strEDITypeID)
                    Case "PO"
                        FillData = FillData_V_PO()
                    Case "PR"
                        FillData = FillData_V_Prod()
                    Case "SM"
                        FillData = FillData_V_SMS()
                End Select
            End If

            If Dataset Is Nothing Then Exit Function
            ' --- Set ProfileDs And EDIDs-----------------------------
            strQry = " SELECT TOP 1 ProfileName,sd.MainDescr as EDIType FROM sysEDIprofileHdr phd " & _
                     " INNER JOIN sysData22 sd on sd.MainID = phd.EDI_Type  and sd.GenID='61' " & _
                     " WHERE  phd.ProfileID='" & strProfileID & "' AND   phd.EDI_Type = '" & strEDITypeID & "'  "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset IsNot Nothing Then
                If Dataset.Tables(0).Rows.Count > 0 Then
                    ltlFormCaption.Text = Trim(Dataset.Tables(0).Rows(0)("ProfileName")) & " - " & Trim(Dataset.Tables(0).Rows(0)("EDIType"))
                End If
            End If
            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Function

        Public Sub FillGrid()
            If (IsNothing(dtDtl) Or Trim(strProfileID) = "" Or Trim(strEDITypeID) = "") Then Exit Sub
            If (Trim(strProfileID) = "O") Then
                Select Case Trim(strEDITypeID)
                    Case "PO"
                        FillGrid_O_PO()
                    Case "PR"
                        FillGrid_Prod("OProd")
                    Case "SM"
                        FillGrid_O_SMS()
                End Select

            ElseIf (Trim(strProfileID) = "V") Then
                Select Case Trim(strEDITypeID)
                    Case "PO"
                        FillGrid_V_PO()
                    Case "PR"
                        FillGrid_Prod("VProd")
                    Case "SM"
                        FillGrid_V_SMS()
                End Select

            End If
        End Sub

#Region "PO"
        Private Function FillData_O_PO() As DataTable
            Dim strSql As String
            FillData_O_PO = Nothing
            ' ------- Load Data From Table--------------------------------------------------
            strSql = " SELECT pRowID, ISNULL(BuyerPoNo,'')  As BuyerPoNo, ISNULL(Season_Code,'')  As Season, " & _
                    "  ISNULL(Supplier_Name,'')  As Supplier, ISNULL(Manufacturer_Name,'')  As Manufacturer, " & _
                    "  ISNULL(CurrencyDescr,'')  As Currency, ISNULL(Price,'')  As Price, " & _
                    "  ISNULL(Order_Type,'') As Order_Type " & _
                    "  FROM EDIXImport_O_PO2 " & _
                    "  WHERE ISNULL(recSkipDt,'') = '' AND ISNULL(recProcessDt,'') = '' "

            If (String.IsNullOrEmpty(hdDateFrom.Value) = False) Then
                strSql &= " And recAddDt > =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, intDtFormat) & " "
            End If
            If (String.IsNullOrEmpty(hdDateTo.Value) = False) Then
                strSql &= " And recAddDt < =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, intDtFormat) & " "
            End If

            Dataset = CommonFxn.GetData(strSql)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData_O_PO = Dataset.Tables(0)
        End Function

        Private Sub FillGrid_O_PO()
            If dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
            Dim strAnchorEDIFile As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderBottomSilver BorderTopSilver' width='10%' colspan='2'>Buyer Po No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Order Type</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Supplier</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Manufacturer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Season</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Currency</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Price</td>")
            If blnEdit Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderRightSilver BorderBottomSilver BorderTopSilver'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkPro, this.checked)'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = " Javascript:CallForm(" & Chr(34) & "OPO" & Chr(34) & "," & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & "); "
                Response.Write("<tr>")

                ' Buyer PoNo
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'  width='2%' >")
                Response.Write("&nbsp;</td>")

                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='8%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("BuyerPoNo") & " </a> ")
                Response.Write("&nbsp;</td>")

                'Order Type
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='10%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'>" & dtDtl.Rows(j).Item("Order_Type") & " </a>")
                Response.Write("&nbsp;</td>")

                ' Supplier
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='20%'> ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'>" & dtDtl.Rows(j).Item("Supplier") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Manufacturer
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='20%'>  ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'>" & dtDtl.Rows(j).Item("Manufacturer") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Season
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='15%'> ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Season") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Currency
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='15%'>  ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'>" & dtDtl.Rows(j).Item("Currency") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Price
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='10%'>  ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Price") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Edit
                If (blnEdit) Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver XXSmall'>")
                    Response.Write("<input type=checkbox id='chkPro' name='chkPro' value='" & dtDtl.Rows(j).Item("pRowID") & "'/>")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='" & 9 + IIf(blnEdit, 1, 0) & "'>&nbsp;</td> </tr>")
            Response.Write("</table>")
            btnProcess.Visible = blnEdit And dtDtl.Rows.Count > 0
        End Sub

        Private Function FillData_V_PO() As DataTable
            Dim strSql As String
            FillData_V_PO = Nothing
            ' ------- Load Data From Table--------------------------------------------------
            strSql = " SELECT  ISNULL(ArticleNo,'') As Article, ISNULL(ItemCode,'') As Item,  " & _
                    "  ISNULL(SupplierName,'') As SupplierName, ISNULL(SupplierOrder,'') As SupplierOrder, " & _
                    "  ISNULL(PortOfLoadingDescr,'') As LoadingPort,ISNULL(Season ,'') As Season ,  " & _
                    "  ISNULL(PaymentTermDescr,'') As PaymentTerm, ISNULL(PriceTermDescr,'') As PriceTerm " & _
                    "  FROM EDIXImport_V_PO " & _
                    "  WHERE ISNULL(recSkipDt,'') = '' AND ISNULL(recProcessDt,'') = '' "

            If (String.IsNullOrEmpty(hdDateFrom.Value) = False) Then
                strSql &= " And recAddDt > =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, intDtFormat) & " "
            End If
            If (String.IsNullOrEmpty(hdDateTo.Value) = False) Then
                strSql &= " And recAddDt < =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, intDtFormat) & " "
            End If

            Dataset = CommonFxn.GetData(strSql)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData_V_PO = Dataset.Tables(0)
        End Function

        Private Sub FillGrid_V_PO()
            If dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
            Dim strAnchorEDIFile As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderBottomSilver BorderTopSilver' width='10%' colspan='2'>Article</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Item</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Supplier</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Supplier Order</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Season</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Loading Port</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Price Term</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Payment Term</td>")
            If blnEdit Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderRightSilver BorderBottomSilver BorderTopSilver'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkPro, this.checked)'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = " Javascript:CallForm(" & Chr(34) & "VPO" & Chr(34) & "," & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & "); "
                Response.Write("<tr>")

                ' Article
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'  width='2%' >")
                Response.Write("&nbsp;</td>")

                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='8%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("BuyerPoNo") & " </a> ")
                Response.Write("&nbsp;</td>")

                'Item
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='10%' > ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Item") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Supplier
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='15%'> ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("SupplierName") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Supplier Order
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='10%'> ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("SupplierOrder") & " </a>  ")
                Response.Write("&nbsp;</td>")

                ' Season
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='15%'>  ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Season") & " </a>  ")
                Response.Write("&nbsp;</td>")

                ' LoadingPort
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='10%'> ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("LoadingPort") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Price Term
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='15%'> ")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("PriceTerm") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Payment Term
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='15%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("PaymentTerm") & " </a>  ")
                Response.Write("&nbsp;</td>")

                ' Edit
                If (blnEdit) Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver XXSmall'>")
                    Response.Write("<input type=checkbox id='chkPro' name='chkPro' value='" & dtDtl.Rows(j).Item("pRowID") & "'/>")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='" & 9 + IIf(blnEdit, 1, 0) & "'>&nbsp;</td> </tr>")
            Response.Write("</table>")
            btnProcess.Visible = blnEdit And dtDtl.Rows.Count > 0
        End Sub
#End Region

#Region "Product"
        Private Function FillData_O_Prod() As DataTable
            Dim strSql As String
            FillData_O_Prod = Nothing
            ' ------- Load Data From Tables--------------------------------------------------
            strSql = " Select Itm.pRowID, Itm.StyleNo as IntroCode, ISNULL(Itm.Product_Descr,'') As Product, " & _
                    "  ISNULL(gCol.MainDescr,ISNULL(Itm.Collection_Code,'')) As Collection, ISNULL(Itm.Descr,'') As ItemDescr " & _
                    "  FROM EDIXImport_O_PR1 Itm " & _
                    "  LEFT JOIN GenMst gCol " & _
                    "  ON Itm.Collection_pID = gCol.pGenRowID AND gCol.GenID ='475' " & _
                    "  WHERE ISNULL(Itm.recSkipDt,'') = '' AND ISNULL(Itm.recProcessDt,'') = '' " & _
                    "  "
            If (String.IsNullOrEmpty(hdDateFrom.Value) = False) Then
                strSql &= " And Itm.recAddDt > =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, intDtFormat) & " "
            End If
            If (String.IsNullOrEmpty(hdDateTo.Value) = False) Then
                strSql &= " And Itm.recAddDt < =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, intDtFormat) & " "
            End If

            Dataset = CommonFxn.GetData(strSql)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData_O_Prod = Dataset.Tables(0)
        End Function

        Private Function FillData_V_Prod() As DataTable
            Dim strSql As String
            FillData_V_Prod = Nothing
            ' ------- Load Data From Tables--------------------------------------------------
            strSql = " SELECT pRowID, ArticleNo As IntroCode, ISNULL(ProductName,'') As Product, " & _
                    "  ISNULL(Collection,'') As Collection, ISNULL(ExtraInfo,'') As ItemDescr " & _
                    "  FROM EDIXImport_V_PR1 " & _
                    "  WHERE ISNULL(recSkipDt,'') = '' AND ISNULL(recProcessDt,'') = '' " & _
                    "  "
            If (String.IsNullOrEmpty(hdDateFrom.Value) = False) Then
                strSql &= " And recAddDt > =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, intDtFormat) & " "
            End If
            If (String.IsNullOrEmpty(hdDateTo.Value) = False) Then
                strSql &= " And recAddDt < =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, intDtFormat) & " "
            End If

            Dataset = CommonFxn.GetData(strSql)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData_V_Prod = Dataset.Tables(0)
        End Function

        Private Sub FillGrid_Prod(ByVal strType As String)
            If dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
            Dim strAnchorEDIFile As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderBottomSilver BorderTopSilver' width='20%' colspan='2'>Intro Code</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Product</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Collection</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='40%'>Description</td>")
            If blnEdit Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderRightSilver BorderBottomSilver BorderTopSilver'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkPro, this.checked)'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = " Javascript:CallForm(" & Chr(34) & strType & Chr(34) & "," & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & "); "
                Response.Write("<tr>")

                ' Intro Code
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'  width='2%' >")
                Response.Write("&nbsp;</td>")

                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='18%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("IntroCode") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Product
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='20%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Product") & " </a>")
                Response.Write("&nbsp;</td>")

                ' Collection
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='20%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Collection") & " </a>")
                Response.Write("&nbsp;</td>")

                ' Description
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='40%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("ItemDescr") & " </a>")
                Response.Write("&nbsp;</td>")

                ' Edit
                If (blnEdit) Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver XXSmall'>")
                    Response.Write("<input type=checkbox id=chkPro name=chkPro value='" & dtDtl.Rows(j).Item("pRowID") & "'/>")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='" & 5 + IIf(blnEdit, 1, 0) & "'>&nbsp;</td> </tr>")
            Response.Write("</table>")
            btnProcess.Visible = blnEdit And dtDtl.Rows.Count > 0
        End Sub
#End Region

#Region "SMS"
        Private Function FillData_O_SMS() As DataTable
            Dim strSql As String
            FillData_O_SMS = Nothing
            ' ------- Load Data From Table--------------------------------------------------
            strSql = " SELECT pRowID,ISNULL(Sms_ID,'') AS SampleRefID, ISNULL(Color_Descr,'') AS Color, ISNULL(Season_Descr,'') AS Season," & _
                    "  ISNULL(ProdCategory_Descr,'') AS ProdCategory, ISNULL(Theme_Descr,'') AS Theme,  " & _
                    "  ISNULL(Product_Descr,'') AS Product" & _
                    "  FROM EDIXImport_O_SM1 " & _
                    "  WHERE ISNULL(recSkipDt,'') = '' AND ISNULL(recProcessDt,'') = '' "

            If (String.IsNullOrEmpty(hdDateFrom.Value) = False) Then
                strSql &= " And recAddDt > =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, intDtFormat) & " "
            End If
            If (String.IsNullOrEmpty(hdDateTo.Value) = False) Then
                strSql &= " And recAddDt < =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, intDtFormat) & " "
            End If

            Dataset = CommonFxn.GetData(strSql)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData_O_SMS = Dataset.Tables(0)
        End Function

        Private Function FillData_V_SMS() As DataTable
            Dim strSql As String
            FillData_V_SMS = Nothing
            ' ------- Load Data From Tables--------------------------------------------------
            strSql = " Select pRowID, Article_No, ArticleDescr, ISNULL(Season,'') as Season, " & _
                    "  ISNULL(SupplierName,'') as Supplier, ISNULL(AgeGroup,'') as AgeGroup, " & _
                    "  ISNULL(ProductName,'') as Product, ISNULL(Type,'') as SampleType " & _
                    "  FROM EDIXImport_V_SM " & _
                    "  WHERE ISNULL(recSkipDt,'') = '' AND ISNULL(recProcessDt,'') = '' "

            If (String.IsNullOrEmpty(hdDateFrom.Value) = False) Then
                strSql &= " And recAddDt > =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, intDtFormat) & " "
            End If
            If (String.IsNullOrEmpty(hdDateTo.Value) = False) Then
                strSql &= " And recAddDt < =  " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, intDtFormat) & " "
            End If

            Dataset = CommonFxn.GetData(strSql)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData_V_SMS = Dataset.Tables(0)
        End Function

        Private Sub FillGrid_O_SMS()
            If dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
            Dim strAnchorEDIFile As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderBottomSilver BorderTopSilver' width='15%' colspan='2'>Sample Ref ID</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Season</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Color</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Product</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Product Category</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Theme</td>")
            If blnEdit Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderRightSilver BorderBottomSilver BorderTopSilver'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkPro, this.checked)'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = " Javascript:CallForm(" & Chr(34) & "OSMS" & Chr(34) & "," & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & "); "
                Response.Write("<tr>")

                ' Sample Ref ID
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'  width='2%' >")
                Response.Write("&nbsp;</td>")

                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='13%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("SampleRefID") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Season
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='15%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Season") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Color
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='15%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Color") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Product
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='20%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Product") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Product Category
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='20%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("ProdCategory") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Theme
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='15%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Theme") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Edit
                If (blnEdit) Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver XXSmall'>")
                    Response.Write("<input type=checkbox id=chkPro name=chkPro value='" & dtDtl.Rows(j).Item("pRowID") & "'/>")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='" & 8 + IIf(blnEdit, 1, 0) & "'>&nbsp;</td> </tr>")
            Response.Write("</table>")
            btnProcess.Visible = blnEdit And dtDtl.Rows.Count > 0
        End Sub

        Private Sub FillGrid_V_SMS()
            If dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
            Dim strAnchorEDIFile As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderBottomSilver BorderTopSilver' width='10%' colspan='2'>Article No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Article</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Season</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Age Group</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Product</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Supplier</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Type</td>")
            If blnEdit Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold ElevenPX BorderLeftWhite BorderRightSilver BorderBottomSilver BorderTopSilver'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkPro, this.checked)'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------

            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = " Javascript:CallForm(" & Chr(34) & "VSMS" & Chr(34) & "," & Chr(34) & dtDtl.Rows(j).Item("pRowID") & Chr(34) & "); "
                Response.Write("<tr>")

                ' Article No.
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'  width='2%' >")
                Response.Write("&nbsp;</td>")

                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='8%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Article_No") & " </a> ")
                Response.Write("&nbsp;</td>")

                ' Article
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='20%' >")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("ArticleDescr") & "  </a> ")
                Response.Write("&nbsp;</td>")

                ' Season
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='15%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Season") & "  </a> ")
                Response.Write("&nbsp;</td>")

                ' AgeGroup
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='10%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("AgeGroup") & "  </a> ")
                Response.Write("&nbsp;</td>")

                ' Product
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='15%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Product") & "  </a> ")
                Response.Write("&nbsp;</td>")

                ' Supplier
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='15%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("Supplier") & "  </a> ")
                Response.Write("&nbsp;</td>")

                ' Type
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='15%'>")
                Response.Write(" <a href='" & strAnchorEDIFile & "' class='questions'> " & dtDtl.Rows(j).Item("SampleType") & "  </a> ")
                Response.Write("&nbsp;</td>")

                ' Edit
                If (blnEdit) Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderBottom BorderRightSilver XXSmall'>")
                    Response.Write("<input type=checkbox id=chkPro name=chkPro value='" & dtDtl.Rows(j).Item("pRowID") & "'/>")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='" & 8 + IIf(blnEdit, 1, 0) & "'>&nbsp;</td> </tr>")
            Response.Write("</table>")
            btnProcess.Visible = blnEdit And dtDtl.Rows.Count > 0
        End Sub
#End Region

#Region " Process File "
        Protected Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            Dim strQry, strQry1 As String
            strQry = ""
            strQry1 = Request("chkPro")
            If Trim(strQry1) = "" Then Exit Sub
            If (Trim(strProfileID) = "O") Then
                Select Case Trim(strEDITypeID)
                    Case "PR"
                        strQry = " EXEC EDIXProcess_O_ProdMultiple "
                End Select

            ElseIf (Trim(strProfileID) = "V") Then
                Select Case Trim(strEDITypeID)
                    Case "PR"
                        strQry = " EXEC EDIXProcess_V_ProdMultiple "
                End Select
            End If

            If strQry = "" Then Exit Sub

            strQry &= " @IDs ='" & strQry1 & "', @LocID ='" & CommonFxn.ApplicationValues.Item("Location") & "'"

            If (CommonFxn.ExecuteQuery(strQry) < 0) Then
                ErrorCode2Msg("Error")
            End If
            ' -- Refresh Data ----------------------------------------------------
            dtDtl = FillData()
            ' --------------------------------------------------------------------
        End Sub
#End Region

        Private Sub ErrorCode2Msg(ByVal str0ErrMsg As String)
            lblErrorMsg.Text = Trim(str0ErrMsg)
            lblErrorMsg.Visible = Trim(str0ErrMsg) <> ""
        End Sub

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXTranNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " + vbNewLine)

            '----------Global Variable Intialization for C1 Wondow Object ------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------

            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pload(){ " + vbNewLine)
            sbScript.Append(" InitJS('EDIXTranNav', EDIXTranNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " + vbNewLine)
            sbScript.Append(" }" + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function exit(){ window.close(); }" + vbNewLine)
            sbScript.Append(" function Home(){ " + vbNewLine)
            sbScript.Append(" parent.location='" & CommonFxn.GMainPage & "' ; }" + vbNewLine)

            '---------------Check Item----------------------------------------------------
            sbScript.Append(" function CheckItemSelection(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" var i, chkCount=0; " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkPro.length == null) { " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkPro.checked) chkCount += 1; } " + vbNewLine)
            sbScript.Append(" else { for (i=0;i<document.Form1.chkPro.length;i++) " + vbNewLine)
            sbScript.Append(" { if (document.Form1.chkPro[i].checked) chkCount += 1; }	} " + vbNewLine)
            sbScript.Append(" if(chkCount < 1) { alert('Select first'); return false; } " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)

            sbScript.Append(" function CallForm(jType,jVal){ " + vbNewLine)
            sbScript.Append(" var url=''; " + vbNewLine)
            sbScript.Append(" switch (jType) { " + vbNewLine)
            sbScript.Append("	case 'OPO': " + vbNewLine)
            sbScript.Append("       url = 'EDIXEntry_O_PO.aspx?OptionID=" & strOptionID & "&RowID='+jVal+''; " + vbNewLine)
            sbScript.Append("       break; " + vbNewLine)
            sbScript.Append("	case 'VPO': " + vbNewLine)
            sbScript.Append("       url = 'EDIXEntry_V_PO.aspx?OptionID=" & strOptionID & "&RowID='+jVal+''; " + vbNewLine)
            sbScript.Append("       break; " + vbNewLine)
            sbScript.Append("	case 'OProd': " + vbNewLine)
            sbScript.Append("       url = 'EDIXEntry_O_PR.aspx?OptionID=" & strOptionID & "&RowID='+jVal+''; " + vbNewLine)
            sbScript.Append("       break; " + vbNewLine)
            sbScript.Append("	case 'VProd': " + vbNewLine)
            sbScript.Append("       url = 'EDIXEntry_V_PR.aspx?OptionID=" & strOptionID & "&RowID='+jVal+''; " + vbNewLine)
            sbScript.Append("       break; " + vbNewLine)
            sbScript.Append("	case 'OSMS': " + vbNewLine)
            sbScript.Append("       url = 'EDIXEntry_O_SMS.aspx?OptionID=" & strOptionID & "&RowID='+jVal+''; " + vbNewLine)
            sbScript.Append("       break; " + vbNewLine)
            sbScript.Append("	case 'VSMS': " + vbNewLine)
            sbScript.Append("       url = 'EDIXEntry_V_SMS.aspx?OptionID=" & strOptionID & "&RowID='+jVal+''; " + vbNewLine)
            sbScript.Append("       break; " + vbNewLine)
            sbScript.Append("   default : " + vbNewLine)
            sbScript.Append("       url = '';" + vbNewLine)
            sbScript.Append(" } " + vbNewLine)
            sbScript.Append(" window.open(url); } " + vbNewLine)

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " + vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub



    End Class
End Namespace


