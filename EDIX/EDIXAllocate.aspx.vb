Namespace BuyerEaseBH

    Partial Class EDIXAllocate
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtTemp As DataTable
        Public strOptionID As String
        Public arrStr(), strStartDate, strEndDate, strValue, strCaptionConfigPrefix, sDataType As String
        Public intDtFormat, intPageSize, intSelectedPage, intTotalPages, iDataType As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXAllocate))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            iDataType = Val(Request("DataType"))

            hdDateFrom.Value = IIf(Trim(Request("hdDateFrom2")) <> "", Trim(Request("hdDateFrom2")), IIf(Trim(hdDateFrom.Value) <> "", hdDateFrom.Value, Trim(Request("StartDate"))))
            hdDateTo.Value = IIf(Trim(Request("hdDateTo2")) <> "", Trim(Request("hdDateTo2")), IIf(Trim(hdDateTo.Value) <> "", hdDateTo.Value, Trim(Request("EndDate"))))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            strCaptionConfigPrefix = IIf(iDataType = 0, "76~21~", "76~13~")
            sDataType = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "01"))

            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            FillData()

            ' --- Set Form Caption ---------------------------------------------
            btnAllocate.Attributes.Add("onclick", "return CheckItemSelection('Do you want to Allocate " & Replace(sDataType, "'", "&#039;") & "?', 0);")
            btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Do you want to Remove " & Replace(sDataType, "'", "&#039;") & "?',1);")
            ltlFormCaption.Text = sDataType + " Allocation"
            ' ------------------------------------------------------------------
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

#End Region

#Region " Fill Data "
        Private Sub FillData()
            Dim strSql As String

            btnAllocate.Visible = False
            btnRemove.Visible = False
            btnAllocateBottom.Visible = False
            btnRemoveBottom.Visible = False
            ' ------- Load Data ---------------------------------------------------------
            If iDataType = 1 Then
                strSql = FillDataSM()
            Else : strSql = FillDataPO()
            End If
            ' ------------------------------------------------------------------------------

            ' --------Execute---------------------------------------------------------------
            If Trim(strSql) = "" Then Exit Sub
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables(0).Rows.Count < 1 Then Exit Sub
            dtDtl = Dataset.Tables(0)
            ' ------- Load Data ---------------------------------------------------------
            btnAllocate.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") And dtDtl.Rows.Count > 0
            btnRemove.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") And dtDtl.Rows.Count > 0
            btnAllocateBottom.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") And dtDtl.Rows.Count > 0 'And intPageSize > 10
            btnRemoveBottom.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") And dtDtl.Rows.Count > 0 'And intPageSize > 10
            ' ------------------------------------------------------------------------------

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            If iDataType < 1 Then 'PO
                dtTemp = dtDtl.DefaultView.ToTable(True, "POHdr_ID")
                intTotalPages = System.Math.DivRem(dtTemp.Rows.Count, intPageSize, intRemainder)
            Else
                intTotalPages = System.Math.DivRem(dtDtl.Rows.Count, intPageSize, intRemainder)
            End If
            'intTotalPages = System.Math.DivRem(dtDtl.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Sub
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub

            If iDataType = 1 Then
                FillGridSM()
            Else : FillGridPO()
            End If

        End Sub
#End Region

#Region " DataType = 0: Purchase Order "
        Private Function FillDataPO() As String
            Dim strSql As String
            strSql = "SELECT POHdr.pRowID AS POHdr_ID, ISNULL(POHdr.IIPoNo,'') AS Temp_PONo, ISNULL(POHdr.ReciptDate,'') AS Temp_PO_Date, ISNULL(POHdr.POType,0) As POType, " & _
                "  ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
                "  ISNULL(POHdr.BuyerPODt,'') AS Buyer_PO_Date, ISNULL(gmSeason.MainDescr,'') As Season, " & _
                "  ISNULL(Cust.DisplayName,'') AS Customer, ISNULL(gmDept.MainDescr,'') As CustDeptDescr, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                "  ISNULL(Ven.DisplayName,'') AS Vendor, ISNULL(itm.IntroCode,'') AS IntroCode, ISNULL(POIH.Qty,0) As Qty, " & _
                "  ISNULL(POIH.CustomerItemRef,'') AS CustomerItemRef, ISNULL(itm.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(itm.ItemNo,'') AS ItemNo, " & _
                "  ISNULL(gmSizeGroup.MainDescr,'') As SizeGroup, ISNULL(gmTheme.MainDescr,'') As Theme, ISNULL(gdCatg.MainDescr,'') As ProdCatg " & _
                "  FROM POHdr  " & _
                "  INNER JOIN AssoHeader Cust ON Cust.pRowID = POHdr.CustomerID " & _
                "  INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                "  LEFT JOIN POItemHdr POIH ON POIH.POID = POHdr.pRowID " & _
                "  LEFT JOIN ItemMst itm ON itm.pRowId = POIH.ItemID " & _
                "  LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                "  LEFT JOIN AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                "  LEFT JOIN GenMst gmDept On gmDept.pGenRowID = aDept.DeptID " & _
                "  LEFT JOIN GenMst gmSizeGroup On gmSizeGroup.pGenRowID = itm.SizeGroupID " & _
                "  LEFT JOIN GenMst gmSeason ON gmSeason.pGenRowId = POHdr.SeasonId And gmSeason.GenID = '005' " & _
                "  LEFT JOIN GenMst gmTheme ON gmTheme.pGenRowId = itm.ThemeID " & _
                "  LEFT JOIN GenMst gdProd On gdProd.pGenRowID = itm.ProdID " & _
                "  LEFT JOIN GenMst gdSCatg On gdSCatg.pGenRowID = gdProd.chrVal3 " & _
                "  LEFT JOIN GenMst gdCatg On gdCatg.pGenRowID = gdSCatg.chrVal1 " & _
                "  WHERE ISNULL(POHdr.MRTeam,'') = ''  "

            If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                strSql &= " AND POHdr.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
            End If
            If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                strSql &= " AND DateAdd(d,-1,POHdr.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
            End If
            If Trim(txtSearch.Value <> "") Then
                strSql &= " And (POHdr.BuyerPONo like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR POHdr.IIPoNo like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR POHdr.IIPoNo = ('" & FrontObject.PadZeros(Replace(Trim(txtSearch.Value), "'", "''"), 3) & "') " & _
                    "       OR POHdr.pRowID = ('" & FrontObject.PadZeros(Replace(Trim(txtSearch.Value), "'", "''"), 3) & "') " & _
                    "       OR Cust.DisplayName like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(AssoBuy.DisplayName,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(gmDept.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR Ven.DisplayName like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(POIH.CustomerItemRef,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(gmSeason.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(itm.ItemNo,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(itm.ItemNo,'') = ('" & FrontObject.PadZeros(Replace(Trim(txtSearch.Value), "'", "''"), 2) & "') " & _
                    "       OR ISNULL(itm.IntroCode,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(itm.IntroCode2,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(itm.ItemBriefDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(gmSizeGroup.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(gmTheme.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "       OR ISNULL(gdCatg.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "  ) "
            End If

            strSql += " ORDER BY POHdr.pRowID "
            Return strSql
        End Function

        Private Sub FillGridPO()
            Dim j, intColLoop, intLastRow, iCheckbox, iPOType As Integer
            Dim strItemDescr, strItemBriefDescr, strSizeGroupDescr, strThemeDescr, strProdCatgDescr, strPOID, strOrderQty As String

            iCheckbox = 0 : iPOType = FrontObject.ComputeDataTable(dtDtl, "Max(POType)", "1=1")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='center' rowspan = '2' valign='middle' class='silver BorderLeftSilver BorderTopSilver XXSmall Bold'>&nbsp;Sr. No. </td>")
            Response.Write("<td nowrap width='8%' align='center' colspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "16")) & "</td>")
            Response.Write("<td nowrap width='8%' align='center' colspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~21~21")) & "</td>")
            Response.Write("<td nowrap width='8%' align='center' rowspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Customer</td>")
            Response.Write("<td nowrap width='8%' align='center' rowspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Department</td>")
            Response.Write("<td nowrap width='8%' align='center' rowspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Buyer</td>")
            If iPOType < 21 Then Response.Write("<td nowrap width='8%' align='center' rowspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Vendor</td>")
            Response.Write("<td nowrap width='8%' align='center' rowspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Season</td>")
            Response.Write("<td nowrap width='40%' align='center' colspan = '6' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Item Details</td>")
            Response.Write("<td nowrap align='center' rowspan = '2' valign='middle' class='silver BorderLeftWhite BorderTopSilver BorderRightSilver XXSmall Bold'>&nbsp;")
            If btnAllocate.Visible Then
                Response.Write("Select&nbsp;")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' rowspan = '2' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>No.</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Date</td>")

            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>No.</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Date</td>")

            Response.Write("<td nowrap width='12%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Particulars</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Order<br/>Qty</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Size Group</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Product<br/>Category</td>")
            Response.Write("<tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            intLastRow = Math.Min(((intSelectedPage + 1) * intPageSize), dtTemp.Rows.Count)
            j = (intSelectedPage * intPageSize) : intColLoop = j
            While j < intLastRow
                strPOID = dtDtl.Rows(intColLoop).Item("POHdr_ID")

                Response.Write("<tr>")

                ' Sr No.
                Response.Write("<td nowrap width='2%' align='right' valign='middle' class='BorderLeftSilver BorderTop questext2'>&nbsp;" & (j + 1) & ".</td>")

                'Buyer PO No.
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Buyer_PO_No")) & "")
                Response.Write("&nbsp;</td>")

                ' Buyer PO Date 
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(intColLoop).Item("Buyer_PO_Date"), 0, True) & "")
                Response.Write("&nbsp;</td>")

                ' Temp PO No.
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Temp_PONo")) & "")
                Response.Write("&nbsp;</td>")

                ' Temp PO Date 
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write(" " & CommonFxn.DateCheck.DateToString(dtDtl.Rows(intColLoop).Item("Temp_PO_Date"), 0, True) & "")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td width='8%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Customer")) & "")
                Response.Write("&nbsp;</td>")

                ' Department
                Response.Write("<td width='8%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("CustDeptDescr")) & "")
                Response.Write("&nbsp;</td>")

                ' Buyer
                Response.Write("<td width='8%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("BuyerDescr")) & "")
                Response.Write("&nbsp;</td>")

                ' Vendor
                If iPOType < 21 Then
                    Response.Write("<td width='8%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                    Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Vendor")) & "")
                    Response.Write("&nbsp;</td>")
                End If

                ' Season
                Response.Write("<td width='8%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Season")) & "")
                Response.Write("&nbsp;</td>")

                strItemDescr = "" : strItemBriefDescr = "" : strOrderQty = "" : strSizeGroupDescr = "" : strThemeDescr = "" : strProdCatgDescr = ""
                Do While intColLoop < dtDtl.Rows.Count
                    If Trim(dtDtl.Rows(intColLoop).Item("POHdr_ID")) <> strPOID Then Exit Do

                    strValue = Trim(dtDtl.Rows(intColLoop).Item("CustomerItemRef"))
                    If Trim(strValue) = "" Then strValue = Trim(dtDtl.Rows(intColLoop).Item("ItemBriefDescr"))
                    If Trim(strValue) = "" Then strValue = Trim(dtDtl.Rows(intColLoop).Item("IntroCode"))
                    If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtDtl.Rows(intColLoop).Item("ItemNo")), 2)

                    If InStr(strItemDescr, "|" & Trim(strValue) & "|") < 1 And Trim(strValue) <> "" Then
                        strItemDescr &= "|" & Trim(strValue) & "|"
                    End If

                    strValue = Trim(dtDtl.Rows(intColLoop).Item("ItemBriefDescr"))
                    If InStr(strItemBriefDescr, "|" & Trim(strValue) & "|") < 1 And Trim(strValue) <> "" Then
                        strItemBriefDescr &= "|" & Trim(strValue) & "|"
                    End If

                    strValue = Val(dtDtl.Rows(intColLoop).Item("Qty"))
                    If InStr(strOrderQty, "|" & Trim(strValue) & "|") < 1 And Trim(strValue) <> "" Then
                        strOrderQty &= "|" & Trim(strValue) & "|"
                    End If

                    strValue = Trim(dtDtl.Rows(intColLoop).Item("SizeGroup"))
                    If InStr(strSizeGroupDescr, "|" & Trim(strValue) & "|") < 1 And Trim(strValue) <> "" Then
                        strSizeGroupDescr &= "|" & Trim(strValue) & "|"
                    End If

                    strValue = Trim(dtDtl.Rows(intColLoop).Item("Theme"))
                    If InStr(strThemeDescr, "|" & Trim(strValue) & "|") < 1 And Trim(strValue) <> "" Then
                        strThemeDescr &= "|" & Trim(strValue) & "|"
                    End If

                    strValue = Trim(dtDtl.Rows(intColLoop).Item("ProdCatg"))
                    If InStr(strProdCatgDescr, "|" & Trim(strValue) & "|") < 1 And Trim(strValue) <> "" Then
                        strProdCatgDescr &= "|" & Trim(strValue) & "|"
                    End If

                    intColLoop += 1
                Loop

                'Item Description 
                Response.Write("<td width='12%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(Replace(Replace(strItemDescr, "||", ", "), "|", "")) & "")
                Response.Write("&nbsp;</td>")

                'Item Brief Descr
                Response.Write("<td width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(Replace(Replace(strItemBriefDescr, "||", ", "), "|", "")) & "")
                Response.Write("&nbsp;</td>")

                ' Order Qty
                Response.Write("<td width='5%' align='right' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(Replace(Replace(strOrderQty, "||", ", "), "|", "")) & "")
                Response.Write("&nbsp;</td>")

                ' Size Group
                Response.Write("<td width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(Replace(Replace(strSizeGroupDescr, "||", ", "), "|", "")) & "")
                Response.Write("&nbsp;</td>")

                'Theme
                Response.Write("<td width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(Replace(Replace(strThemeDescr, "||", ", "), "|", "")) & "")
                Response.Write("&nbsp;</td>")

                'Product Category
                Response.Write("<td width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(Replace(Replace(strProdCatgDescr, "||", ", "), "|", "")) & "")
                Response.Write("&nbsp;</td>")

                ' Add Checkbox 
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderTop BorderLeft BorderRightSilver questext2'>")
                If btnAllocate.Visible Then
                    Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value ='" & Trim(strPOID) & "' />")
                    iCheckbox += 1
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                ' ------------------------------------------------------------------------------------------
                Response.Write("</tr>")

                j += 1
            End While

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (16 + IIf(iPOType < 21, 1, 0)) & "'>&nbsp;")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " DataType = 1: Sampling "
        Private Function FillDataSM() As String
            Dim strSql As String
            strSql = " SELECT SR.pRowID, SR.RqstDT, SR.ReqdDt, ISNULL(SR.SampleSubRefID,'') As SampleSubRefID, " & _
                " ISNULL(SR.SampleRefOrderNo,'') As SampleRefOrderNo,  " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(Dept.MainDescr,'') as Department, ISNULL(acBuyer.DisplayName,'') as Buyer, " & _
                " ISNULL(SR.CustRefNo,'') As CustRefNo, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(SR.ItemDescr,'') As ItemDescr, ISNULL(gmSeason.MainDescr,'') As Season, " & _
                " ISNULL(ItemMst.ItemBriefDescr,'') As ItemBriefDescr, ISNULL(ItemMst.IntroCode,'') AS IntroCode,  " & _
                " ISNULL(ItemMst.ItemNo,'') As ItemNo, ISNULL(gmSizeGroup.MainDescr,'') As SizeGroup, ISNULL(gmTheme.MainDescr,'') As Theme " & _
                " FROM SampleRqstHdr SR " & _
                " INNER JOIN AssoHeader Cust On Cust.pRowID = SR.CustomerID " & _
                " INNER JOIN AssoHeader Ven On Ven.pRowID = SR.VendorID " & _
                " LEFT JOIN ItemMst On ItemMst.pRowID = SR.ItemID " & _
                " LEFT JOIN AssoContact acBuyer On acBuyer.pRowID = SR.CustBuyerID " & _
                " LEFT JOIN AssoDepartment BuyDept On BuyDept.AssoMainID = Cust.AssociateTypeID " & _
                "            And BuyDept.AssoID = Cust.pRowID And BuyDept.pRowID = SR.CustDeptID " & _
                " LEFT JOIN GenMst Dept On Dept.pGenRowID = BuyDept.DeptID " & _
                " LEFT JOIN GenMst gmSizeGroup On gmSizeGroup.pGenRowID = ItemMst.SizeGroupID " & _
                " LEFT JOIN GenMst gmSeason ON gmSeason.pGenRowId = SR.SeasonID " & _
                " LEFT JOIN GenMst gmTheme ON gmTheme.pGenRowId = ItemMst.ThemeID " & _
                " WHERE ISNULL(SR.MRTeam,'') = '' "

            If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                strSql &= " AND SR.recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
            End If
            If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                strSql &= " AND DateAdd(dd,-1,SR.recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
            End If
            If Trim(txtSearch.Value <> "") Then
                strSql &= " And (Cust.DisplayName like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR Ven.DisplayName like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(SR.SampleSubRefID,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(SR.SampleRefOrderNo,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(SR.CustRefNo,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(acBuyer.DisplayName,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(Dept.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(SR.ItemDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR  ISNULL(gmSeason.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(ItemMst.ItemBriefDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(ItemMst.IntroCode,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(ItemMst.ItemNo,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(ItemMst.ItemNo,'') = ('" & FrontObject.PadZeros(Replace(Trim(txtSearch.Value), "'", "''"), 2) & "') " & _
                    "   OR ISNULL(gmSizeGroup.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    "   OR ISNULL(gmTheme.MainDescr,'') like ('%" & Replace(Trim(txtSearch.Value), "'", "''") & "%') " & _
                    " ) "
            End If

            strSql += " ORDER BY SR.pRowID "
            Return strSql
        End Function
        Private Sub FillGridSM()
            Dim j, intColLoop As Integer
            Dim strSRID As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='32%' colspan='6' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver XXSmall Bold'>" & sDataType & "</td>")
            Response.Write("<td nowrap width='7%' rowspan='2' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Customer </td>")
            Response.Write("<td nowrap width='7%' rowspan='2' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Department</td>")
            Response.Write("<td nowrap width='7%' rowspan='2' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Buyer</td>")
            Response.Write("<td nowrap width='7%' rowspan='2' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Vendor</td>")
            Response.Write("<td nowrap width='6%' rowspan='2' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Season</td>")
            Response.Write("<td nowrap width='32%' colspan='6' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>Item Particulars</td>")
            Response.Write("<td nowrap width='2%' rowspan='2' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver BorderRightSilver XXSmall Bold'>&nbsp;")
            If btnAllocate.Visible Then
                Response.Write("Select&nbsp;")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id = 'chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr>")
            Response.Write("<td nowrap width='10%' colspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopWhite XXSmall Bold'>ID</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~21")) & "</td>") ' Request Date
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~22")) & "</td>") ' Required By Date
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>SO Order No.</td>")
            Response.Write("<td nowrap width='7%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>SO Ref.</td>")

            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~13~17")) & "</td>") ' Customer Item Ref
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "</td>") ' Item Brief Descr
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Code</td>") ' Intro Code
            Response.Write("<td nowrap width='7%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Description</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>Size Group</td>")
            Response.Write("<td nowrap width='5%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopWhite XXSmall Bold'>" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "</td>")
            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow, iCheckbox As Integer
            iCheckbox = 0
            intStartRow = (intSelectedPage * intPageSize)
            j = intStartRow : intColLoop = intStartRow
            While intColLoop <= dtDtl.Rows.Count - 1 And j < ((intSelectedPage + 1) * intPageSize)
                strSRID = dtDtl.Rows(intColLoop).Item("pRowID")

                Response.Write("<tr>")

                ' Sr No.
                Response.Write("<td nowrap width='2%' align='right' valign='middle' class='BorderLeftSilver BorderTop questext2'>&nbsp;" & (j + 1) & ".</td>")

                ' SR ID
                Response.Write("<td nowrap width='10%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "")
                Response.Write("&nbsp;</td>")

                ' Rqst Date
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(intColLoop).Item("RqstDT"), 0, True) & "")
                Response.Write("&nbsp;</td>")

                ' Reqd by Date
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(intColLoop).Item("ReqdDt"), 0, True) & "")
                Response.Write("&nbsp;</td>")

                ' SO Order No.
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("SampleRefOrderNo")) & "")
                Response.Write("&nbsp;</td>")

                ' SO Ref No.
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("SampleSubRefID")) & "")
                Response.Write("&nbsp;</td>")

                ' Customer
                Response.Write("<td width='7%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Customer")) & "")
                Response.Write("&nbsp;</td>")

                ' Department
                Response.Write("<td width='7%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Department")) & "")
                Response.Write("&nbsp;</td>")

                ' Buyer
                Response.Write("<td width='7%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Buyer")) & "")
                Response.Write("&nbsp;</td>")

                ' Vendor
                Response.Write("<td width='7%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Vendor")) & "")
                Response.Write("&nbsp;</td>")

                ' Season
                Response.Write("<td width='6%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(intColLoop).Item("Season")) & "")
                Response.Write("&nbsp;</td>")

                ' CustRefNo
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("CustRefNo")) & "")
                Response.Write("&nbsp;</td>")

                ' Item Brief Descr
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("ItemBriefDescr")) & "")
                Response.Write("&nbsp;</td>")

                ' Intro Code
                Response.Write("<td nowrap width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("IntroCode")) & "")
                Response.Write("&nbsp;</td>")

                ' Item Description 
                Response.Write("<td width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("ItemDescr")) & "")
                Response.Write("&nbsp;</td>")

                ' Size Group 
                Response.Write("<td width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("SizeGroup")) & "")
                Response.Write("&nbsp;</td>")

                ' Theme
                Response.Write("<td width='5%' align='left' valign='middle' class='BorderTop BorderLeft questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("Theme")) & "")
                Response.Write("&nbsp;</td>")

                ' Add Checkbox 
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderTop BorderLeft BorderRightSilver questext2'>")
                If btnAllocate.Visible Then
                    Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value ='" & Trim(strSRID) & "' />")
                    iCheckbox += 1
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                ' ------------------------------------------------------------------------------------------

                Response.Write("</tr>")

                intColLoop += 1
                j += 1
            End While

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='18'>&nbsp;")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region "Remove"
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strIDs, arrRow() As String
            Dim i As Integer

            strIDs = Request("hdIDs")
            If Trim(strIDs) = "" Then Exit Sub
            arrRow = strIDs.Split("|")

            For i = 0 To arrRow.Length - 1
                If iDataType = 1 Then
                    If Not POFxn.RemoveSR(arrRow(i)) Then ErrorCode2Msg("Error: Could not Remove " & sDataType & ".")
                Else
                    If (POFxn.RemovePO(arrRow(i)) <> "") Then ErrorCode2Msg("Error: Could not Remove " & sDataType & ".")
                End If
            Next

            ' -- Refresh Data ----------------------------------------------------
            FillData()
            ' --------------------------------------------------------------------
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXMRTeamMap_PO,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            '----------Page Load-----------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            '------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------


            sbScript.Append(" function pload(){ " & vbNewLine)
            sbScript.Append("  InitJS('EDIXAllocate', EDIXAllocate, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            '----------Exit----------------------------------------------------
            sbScript.Append(" function Home(){ parent.location='" & CommonFxn.GMainPage & "' ; }" & vbNewLine)
            '------------------------------------------------------------------

            '----------Click Bottom Button ------------------------------------
            sbScript.Append(" function ClickAllocateButton() { " & vbNewLine)
            sbScript.Append("   document.getElementById('" & btnAllocate.ClientID & "').click();  " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)

            sbScript.Append(" function ClickRemoveButton() { " & vbNewLine)
            sbScript.Append("   document.getElementById('" & btnRemove.ClientID & "').click();  " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            '----------Check Item----------------------------------------------
            sbScript.Append("function CheckItemSelection(jConfirmMessage,jType) { " & vbNewLine) ' jType = 0 For Allocation, 1 For Delete
            sbScript.Append("   var i, oObj, sIDs = '', iLen, sRtnVal; " & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       sIDs += (IsBlank(sIDs) ? '' : '|') + oObj.value;" & vbNewLine)

            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(sIDs)) { " & vbNewLine)
            sbScript.Append("       alert('Select " & Replace(sDataType, "'", "&#039;") & " first');" & vbNewLine)
            sbScript.Append("       return false;" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            sbScript.Append("   if (jType < 1) { " & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/EDIX/EDIXAllocationHelp.aspx?OptionID=" & strOptionID & "&DataType=" & iDataType & "&RowIDs='+sIDs+'&PostActionButton=" & btnSearchGo.ClientID & "', 'Electronic Data Interchange', 1, false, false, 500, 400);" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            sbScript.Append("   else {  " & vbNewLine)
            sbScript.Append("   SetValueByID('hdIDs', '', sIDs);" & vbNewLine)
            sbScript.Append("       return ConfirmMessage(jConfirmMessage); " & vbNewLine)
            sbScript.Append("   }  " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
