Namespace BuyerEaseBH
    Partial Class SampleInvoiceNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public blnAdd, blnEdit, blnApprove, blnView, blnDelete, blnAddItem, blnAddOffer, blnAddSample As Boolean
        Public strOptionID, strStyleID, strParamString, strParamText, arrParamString() As String
        Public strRemoveStatus As String
        Public intDtFormat, intMode, intLoadUserSelection, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(SampleInvoiceNav))

            'Put user code to initialize the page here

            Dim intLoop As Integer
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strRemoveStatus = ""
            intDtFormat = intMode = intLoadUserSelection = intOpenMode = 0
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))

            strParamString = Trim(Request("ParamInfo"))
            strParamText = Trim(Request("ParamText"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            'Initialize user rights
            '==================================================================================================
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            '==================================================================================================
            intMode = IIf(blnEdit, 2, IIf(blnAdd, 1, 0))

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("009", strParamText)
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()
            ErrorCode2Msg()

            Me.Title = "Sample Invoice"


        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            ' ---------------------------------------------------------------------------
            strSql = " Select SiHdr.pRowID,ISNULL(SiHdr.SampleInvoiceNo,'') As SampleNo, ISNULL(SiHdr.SampleDate,'') as SampleDate,  " & _
                     " SiHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer,  " & _
                     " ISNULL(AssoBuy.DisplayName,'') as BuyerDescr,  " & _
                     " ISNULL(GenDept.MainDescr,'') as CustomerDepartment,  " & _
                     " ISNULL(Co.DisplayName,'') as CompanyName,  " & _
                     " ISNULL(GenC.MainDescr,'') as CurrencyDescr, ISNULL(GenSea.MainDescr, '') as SeasonDescr,    " & _
                     " (Select Count(*) from Enclosures e1 Where e1.ContextType = '85' And e1.ContextID = SiHdr.pRowID) As EnclCount,  " & _
                     " ISNULL(um.UserName,'') As recUserName, 0 as recDirty , ISNULL(Status,'0') as Status " & _
                     " " & _
                     " From Sample_InvoiceHdr SiHdr  " & _
                     " Inner Join AssoHeader Cust On Cust.pRowID = SiHdr.CustomerID   " & _
                     " Left Join AssoHeader Co On Co.pRowID = SiHdr.CompanyID  " & _
                     " Left Join AssoContact AssoBuy On AssoBuy.pRowID = SiHdr.BuyerID   And AssoBuy.ContType <= '30'  " & _
                     " Left Join AssoDepartment aDept On aDept.pRowID = SiHdr.DeptID  " & _
                     " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID  " & _
                     " Left Join GenMst GenC On GenC.pGenRowID = SiHdr.CurrencyID  " & _
                     " Left Join GenMst GenSea On GenSea.pGenRowID = SiHdr.SeasonID  " & _
                     " Left Join UserMaster um On um.pUserID = SiHdr.recUser  " & _
                     " Where(1 = 1 And 1 > 0)"
            If strList <> "" Then strSql &= " And " & strList

            ' --------------------------------------------------------

            ' -- Quick Search ----------------------------------------

            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)

                strSql &= " AND ( SiHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or SiHdr.SampleInvoiceNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or SiHdr.SampleInvoiceNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenC.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(GenSea.Abbrv,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' ) " & _
                "   "
            End If

            ' == Advance Search ============================================================================

            If Trim(arrParamString(2)) <> "" Then strSql &= " And  SiHdr.SampleDate >=" + CommonFxn.DateCheck.GetStr2DateToSave(Replace(arrParamString(2), "'", ""), intDtFormat) + ""
            If Trim(arrParamString(3)) <> "" Then strSql &= " And  SiHdr.SampleDate <=" + CommonFxn.DateCheck.GetStr2DateToSave(Replace(arrParamString(3), "'", ""), intDtFormat) + ""
            If Trim(arrParamString(23)) <> "" Then strSql &= " And  SiHdr.CompanyID ='" + arrParamString(23) + "'"
            If Trim(arrParamString(26)) <> "99" And Trim(arrParamString(26)) <> "" Then strSql &= " And  Convert(int,SiHdr.Status) =" + arrParamString(26)
            If Trim(arrParamString(47)) <> "" Then strSql &= " And SiHdr.SampleNo like '%" + Replace(Trim(arrParamString(47)), "'", "''") + "%' "

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strSql &= FrontObject.GetMultiSelectionHelp(" SiHdr.CustomerID  ", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp(" SiHdr.DeptID  ", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp(" SiHdr.BuyerID  ", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp(" SiHdr.SeasonID  ", Trim(arrParamString(84)))
            strSql &= FrontObject.GetMultiSelectionHelp(" SiHdr.CurrencyID  ", Trim(arrParamString(85)))
            strSql &= FrontObject.GetMultiSelectionHelp(" SiHdr.PriceTermID  ", Trim(arrParamString(86)))
            strSql &= FrontObject.GetMultiSelectionHelp(" SiHdr.PaymentID  ", Trim(arrParamString(87)))
            ' -- End - Selection Criteria ----------------------------

            ' == End - Advance Search ======================================================================


            strSql &= " Order By SiHdr.pRowID Desc"
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub
            FillGridList()
        End Sub
        Private Sub FillGridList()
            Dim strSql, strValue1, strValue2, strSIRowID, strDate, strHdrMsg, strItemBody, strToolTip, strSiItemsBody, strSiItemToolTip As String
            Dim j, intLoop, intCnt00, intCnt20, intAllCommentCount, intUnreadCommentCount As Integer
            Dim blnHdrhasItem As Boolean

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            '------------ Header--------------------------------------------------------
            Response.Write("<tr>")

            'Invoice Number
            Response.Write("<td rowspan='2' nowrap align='center' valign='middle' colspan='3' class='silver BorderLeftSilver BorderRightWhite Bold XSmall'>&nbsp;</td>")
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>Invoice No.</td>")


            ' Date
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
            Response.Write("Date </td>")

            ' Customer
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
            Response.Write("Customer </td>")

            ' Customer's Department
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
            Response.Write("Department</td>")

            ' Buyer
            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>")
            Response.Write("Buyer</td>")

            'Items
            Response.Write("<td nowrap  align='center' valign='middle' colspan='7' class='silver Bold XSmall BorderRightWhite BorderBottomWhite'>")
            Response.Write("Items</td>")

            'Remove

            Response.Write("<td nowrap rowspan='2' align='center' valign='middle' class='silver Bold XSmall BorderRightWhite'>Select")
            Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Item Code</td>")
            Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Patrticulars</td>")
            Response.Write("<td nowrap  align='center' valign='middle'  class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Qty.</td>")

            Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Price</td>")
            Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("CBM</td>")
            Response.Write("<td nowrap  align='center' valign='middle'  class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("Amount</td>")

            Response.Write("<td nowrap  align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite '>")
            Response.Write("NetWeight</td>")

            Response.Write("</tr>")

            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            strSIRowID = ""
            Dim intStartRow, intRowCount As Integer
            Dim strStatusValue, strValue As String

            intStartRow = (intSelectedPage * intPageSize)
            intRowCount = 0

            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                ' -- Load SI Item Details ------------------------------------------
                strSql = "Select pRowID, SampleIncHdrID," & _
                        " ISNULL(ItemCode,'') as ItemCode, ISNULL(Particulars,'') As Particulars, ISNULL(Sample_Qty,'') as Qty, " & _
                        " ISNULL(Price,0) As Price, ISNULL(CBM,0) As CBM, ISNULL(Amount,0) As Amount, ISNULL(shp.MainDescr,'') As ShipVia,   " & _
                        " ISNULL(NetWeight,0) As NetWeight, ISNULL(GrossWeight,0) As GrossWeight " & _
                        " FROM Sample_InvoiceDtl " & _
                        " left join genMst shp on shp.pGenRowId=ShipVia " & _
                        " where SampleIncHdrID = '" & dtDtl.Rows(j).Item("pRowID") & "' " & _
                        " Order By SampleIncHdrID"
                ' ------------------------------------------------------------------

                ' ------------------------------------------------------------------
                Dataset = CommonFxn.GetData(strSql)
                dtItem = Dataset.Tables(0)

                strHdrMsg = "Sample Invoice"
                strStatusValue = "" : strValue = ""


                blnHdrhasItem = dtItem.Rows.Count > 0
                For intLoop = 0 To Math.Max(1, dtItem.Rows.Count) - 1

                    Response.Write("<tr>")
                    If strSIRowID <> dtDtl.Rows(j).Item("pRowID") Then

                        ' Icon
                        strStatusValue = IIf(dtDtl.Rows(j).Item("Status") = "65", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue), _
                                             IIf(dtDtl.Rows(j).Item("Status") = "50", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue), _
                                                 IIf(dtDtl.Rows(j).Item("Status") = "20", FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue))))
                        strToolTip = ""
                        intCnt00 = intCnt00 + IIf(Val(Trim(dtDtl.Rows(j).Item("Status"))) = 0, 1, 0)
                        intCnt20 = intCnt20 + IIf((Val(Trim(dtDtl.Rows(j).Item("Status"))) > 0) And (Val(Trim(dtDtl.Rows(j).Item("Status"))) <> 60) And (Val(Trim(dtDtl.Rows(j).Item("Status"))) <> 65), 1, 0)
                        Response.Write("<td nowrap  rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='center' valign='top' class='BorderLeft BorderBottom XXSmall'>")
                        Response.Write("<img src='" & strStatusValue & "' />")
                        Response.Write("</td>")

                        ' Comment

                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "COMMENTS" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                         & Chr(34) & "85" & Chr(34) & "," _
                        & Chr(34) & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & Chr(34) & "," _
                        & Chr(34) & strOptionID & Chr(34) & "," _
                        & Chr(34) & "Buyer PO No. - " & Replace(Trim(dtDtl.Rows(j).Item("SampleNo")), "'", "&#39;") & "; " _
                        & "Customer - " & Replace(Trim(dtDtl.Rows(j).Item("CustomerID")), "'", "&#39;") & Chr(34) & ")"

                        intAllCommentCount = 0 : intUnreadCommentCount = 0
                        strValue1 = POFxn.GetCommentIcon("85", Trim(dtDtl.Rows(j).Item("pRowID")), intAllCommentCount, intUnreadCommentCount, CommonFxn.User.ID)
                        strValue2 = IIf(intAllCommentCount < 1, "", IIf(intUnreadCommentCount < 1, "", Format(intUnreadCommentCount, "#") & " of ") & Format(intAllCommentCount, "#") & " ") & "Comments"
                        Response.Write("<td nowrap  rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='center' valign='top' class='BorderBottom XXSmall'>")
                        Response.Write("<img style='cursor: pointer' alt='" & strValue2 & "' src='" & strValue1 & "' onclick='" & strValue & "' />")
                        Response.Write("</td>")

                        strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," _
                            & Chr(34) & "85" & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & ")" '& "," _

                        Response.Write("<td nowrap  rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='center' valign='top' class='BorderBottom BorderRight XXSmall'>")
                        If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                            strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_saveall.gif"
                            Response.Write("<img style='cursor: pointer' alt='" & Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "'>")
                        Else
                            Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        strDate = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("SampleDate"), intDtFormat)
                        ' ------ Build Tooltip Text --------------------------------------------------
                        strItemBody = ""
                        strItemBody = "Invoice ID - " & FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3) & "<br />"
                        If Trim(dtDtl.Rows(j).Item("SampleNo")) <> "" Then strItemBody &= "<b> Invoice No.:</b> " & Replace(Trim(dtDtl.Rows(j).Item("SampleNo")), "'", "&#039;") & "<br />"
                        If dtDtl.Rows(j).Item("Customer") <> "" Then strItemBody &= "<b>Customer:</b> " & Trim(dtDtl.Rows(j).Item("Customer")) & "<br />"
                        If Trim(dtDtl.Rows(j).Item("SampleDate")) <> "" Then strItemBody &= "<b>Invoice Date:</b> " & strDate & "<br />"
                        If Trim(dtDtl.Rows(j).Item("BuyerDescr")) <> "" Then strItemBody &= "<b>Buyer:</b> " & Trim(dtDtl.Rows(j).Item("BuyerDescr")) & "<br />"
                        If dtDtl.Rows(j).Item("CustomerDepartment") <> "" Then strItemBody &= "<b>Department:</b> " & Trim(dtDtl.Rows(j).Item("CustomerDepartment")) & "<br />"
                        If dtDtl.Rows(j).Item("SeasonDescr") <> "" Then strItemBody &= "<b>Session:</b> " & Trim(dtDtl.Rows(j).Item("SeasonDescr")) & "<br />"
                        If dtDtl.Rows(j).Item("CurrencyDescr") <> "" Then strItemBody &= "<b>Currency:</b> " & Trim(dtDtl.Rows(j).Item("CurrencyDescr")) & "<br />"

                        strToolTip = ""
                        strHdrMsg = dtDtl.Rows(j).Item("SampleNo")
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strToolTip = "title='header=[" & Replace(Trim(strHdrMsg), "'", "&#039;") & " &nbsp; " _
                                & "<sup class=ErrorMessage>" & IIf(Val(dtDtl.Rows(j).Item("Status")) = 0, "Open", IIf(Val(dtDtl.Rows(j).Item("Status")) = 20, "Ready", IIf(Val(dtDtl.Rows(j).Item("Status")) = 50, "Cancel", "Closed"))) & "</sup>" _
                                & "] " _
                                & "body=[<span>" & strItemBody & "</span>]'"
                        End If

                        strValue1 = "javascript:jsCallMasterForm(" & Chr(34) & "PRESALES_SMS_Invoice" & Chr(34) & ", " & _
                                    "" & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & intMode & Chr(34) & ", " & _
                                    "" & Chr(34) & strOptionID & Chr(34) & ")"
                        'Invoice No 
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='left'  valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("SampleNo")) & "</a>")
                        Response.Write("</td>")

                        ' Invoice Date
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' align='left'  valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' href='" & strValue1 & "'>" & strDate & "</a>")
                        Response.Write("</td>")

                        'Customer
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left' valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions'href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("Customer")) & "</a>")
                        Response.Write("&nbsp;</td>")


                        'Customer Department
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left'  valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("CustomerDepartment")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Buyer
                        Response.Write("<td " & strToolTip & " rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "'  align='left'   valign='top' class='BorderRight BorderBottom'>")
                        Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(dtDtl.Rows(j).Item("BuyerDescr")) & "</a>")
                        Response.Write("&nbsp;</td>")

                    End If
                    If blnHdrhasItem Then
                        strItemBody = ""
                        '------ToolTip-------------
                        strSiItemsBody = ""
                        If Trim(dtDtl.Rows(j).Item("SampleNo")) <> "" Then strSiItemsBody &= "<b> Sample No.:</b> " & Replace(Trim(dtDtl.Rows(j).Item("SampleNo")), "'", "&#039;") & "<br />"
                        If dtItem.Rows(intLoop).Item("ItemCode") <> "" Then strSiItemsBody &= "<b>Item Code:</b> " & Trim(dtItem.Rows(intLoop).Item("ItemCode")) & "<br />"
                        If dtItem.Rows(intLoop).Item("Particulars") <> "" Then strSiItemsBody &= "<b>Particulars:</b> " & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "<br />"
                        If Val(dtItem.Rows(intLoop).Item("Price").ToString()) <> 0 Then strSiItemsBody &= "<b>Price:</b> " & Trim(Format(dtItem.Rows(intLoop).Item("Price"), "##,###.##")) & "<br />"
                        If Val(dtItem.Rows(intLoop).Item("Amount").ToString()) <> 0 Then strSiItemsBody &= "<b>Amount:</b> " & Trim(Format(dtItem.Rows(intLoop).Item("Amount"), "##,###.##")) & "<br />"
                        If Val(dtItem.Rows(intLoop).Item("GrossWeight").ToString()) <> 0 Then strSiItemsBody &= "<b>Gross Weight:</b> " & Trim(Format(dtItem.Rows(intLoop).Item("GrossWeight"), "##,###.##")) & "<br />"

                        strSiItemToolTip = ""
                        If Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0 Then
                            strSiItemToolTip = "title='header=[" & Replace(Trim(strHdrMsg), "'", "&#039;") & "&nbsp;" _
                                    & "<sup class=ErrorMessage>" & IIf(Val(dtDtl.Rows(j).Item("Status")) = 0, "Open", IIf(Val(dtDtl.Rows(j).Item("Status")) = 20, "Ready", IIf(Val(dtDtl.Rows(j).Item("Status")) = 50, "Cancel", "Closed"))) & "</sup>" _
                                    & "] " _
                                    & "body=[<span>" & strSiItemsBody & "</span>]'"
                        End If

                        ' Item Code
                        Response.Write("<td " & strSiItemToolTip & " align='Left'  valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions'  href='" & strValue1 & "'>")
                        Response.Write(FrontObject.removeZeros(dtItem.Rows(intLoop).Item("ItemCode")))
                        Response.Write("</a>&nbsp;</td>")

                        ' Patrticular
                        Response.Write("<td " & strSiItemToolTip & " align='Left'  valign='top'  class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions'  href='" & strValue1 & "'>")
                        Response.Write("" & Trim(dtItem.Rows(intLoop).Item("Particulars")) & "")
                        Response.Write("</a>&nbsp;</td>")

                        ' Set Qty
                        Response.Write("<td " & strSiItemToolTip & " align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions'  href='" & strValue1 & "'>")
                        Response.Write(" " & Trim(Format(dtItem.Rows(intLoop).Item("Qty"), "##,###.##")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        ' Price
                        Response.Write("<td " & strSiItemToolTip & " align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions' href='" & strValue1 & "'> " & Trim(Format(dtItem.Rows(intLoop).Item("Price"), "##,###.##")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        'CBM   
                        Response.Write("<td " & strSiItemToolTip & " align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions' href='" & strValue1 & "'> " & Trim(Format(dtItem.Rows(intLoop).Item("CBM"), "##,###.##")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        'Amount 
                        Response.Write("<td " & strSiItemToolTip & " align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(Format(dtItem.Rows(intLoop).Item("Amount"), "##,###.##")) & "</a>")
                        Response.Write("&nbsp;</td>")

                        'NetWeight 
                        Response.Write("<td " & strSiItemToolTip & " align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("<a class='questions' href='" & strValue1 & "'>" & Trim(dtItem.Rows(intLoop).Item("NetWeight")) & "</a>")
                        Response.Write("&nbsp;</td>")

                    Else
                        ' Item Code
                        Response.Write("<td  align='Left'  valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' Patrticulars
                        Response.Write("<td  align='Left'  valign='top'  class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' Set Qty
                        Response.Write("<td  align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' Price    
                        Response.Write("<td  align='Left'  valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' CBM 
                        Response.Write("<td  align='Left'  valign='top'  class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")

                        ' Amount 
                        Response.Write("<td  align='right' valign='top' class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")


                        ' NetWeight 
                        Response.Write("<td  align='Left'  valign='top'  class='BorderRight  BorderBottom' >")
                        Response.Write("&nbsp;</td>")
                    End If
                    If strSIRowID <> dtDtl.Rows(j).Item("pRowID") Then

                        Response.Write("<td align='center' rowspan='" & Math.Max(dtItem.Rows.Count, 1) & "' valign='top' class='BorderRight BorderBottom'>")
                        ' Remove Checkbox
                        If (blnApprove Or blnDelete) Then
                            Response.Write("<input type='checkbox'  id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "'" & IIf((dtDtl.Rows(j).Item("Status") = "60" Or dtDtl.Rows(j).Item("Status") = "65"), "disabled", "") & " " & _
                                        "   value='" & dtDtl.Rows(j).Item("Status") & "|" & dtDtl.Rows(j).Item("pRowID") & "|" & dtDtl.Rows(j).Item("SampleNo") & "' />")
                        End If
                        Response.Write("&nbsp;</td>")
                    End If
                    strSIRowID = dtDtl.Rows(j).Item("pRowID")
                    Response.Write("</tr>")
                Next
            Next
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & dtDtl.Rows.Count & "' />")
            Response.Write("</table>")

            Response.Write(" <table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' class='questext2' >")
            Response.Write("&nbsp;<img alt='Open' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.OpenBlue) & "' />&nbsp;Open;&nbsp;")
            Response.Write("&nbsp;<img alt='Ready' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Ready;&nbsp;")
            Response.Write("&nbsp;<img alt='Cancel' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossBlue) & "' />&nbsp;Cancel;&nbsp;")
            Response.Write("&nbsp;<img alt='Closed' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CloseBlue) & "' />&nbsp;Closed;&nbsp;")

            Response.Write("&nbsp;&nbsp;&nbsp;<img alt='No Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipEmpty) & "' />No Comments&nbsp;")
            Response.Write("&nbsp;<img alt='Comments' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipIcon) & "' />Comments&nbsp;")
            Response.Write("&nbsp;<img alt='Comments Unread' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.ClipRed) & "' />Comments Unread&nbsp;")

            Response.Write("  <td align='right' valign='top' class='questext2'>")
            If intCnt00 > 0 And blnApprove Then
                Response.Write("<input type='button' id='btnReady'  class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Ready' name='btnReady'  onclick='javascript:BulkAction(20," & Chr(34) & "Ready" & Chr(34) & ");' />&nbsp;")
            End If
            If intCnt20 > 0 And blnApprove Then
                Response.Write("<input type='button' id='btnRework'  class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Rework' name='btnRework'  onclick='javascript:BulkAction(0," & Chr(34) & "Rework" & Chr(34) & ")' />&nbsp;")
            End If
            If blnDelete Then
                Response.Write("<input type='button' id='btnRemove'  class='InputButtonBorder XXSmall' style='width: 60px; height: 20px;text-align:center' value='Remove' name='btnRemove'  onclick='javascript:BulkAction(7," & Chr(34) & "Remove" & Chr(34) & ");' />&nbsp;")
            End If
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Delete, Cancel, Close, Rework "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim strTemp, arrCheck(), arrChk() As String
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            strTemp = ""
            iAction = Val(Request("hdBulkActionType"))
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If arrChk(0) <> 60 And arrChk(0) <> 65 Then ' if dispatched or deliverd then not remove,ready,rework
                    If iAction = 7 Then
                        strTemp = POFxn.RemoveSample_Invoice(arrCheck(i))
                    ElseIf iAction = 20 Or iAction = 0 Then
                        strTemp = POFxn.SaveSample_InvoiceStatus(arrCheck(i), iAction, Trim(Request("hdCancelReason")))
                        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                                               & IIf(Trim(strTemp) <> "", 0, 1) & "`" & arrChk(2)
                    End If
                End If
            Next
            dtDtl = FillData()
        End Sub
#End Region

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            tblError.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.SampleInvoiceNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SAMPLEINVOICENAV', SampleInvoiceNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '---------- Global Variable Intialization for C1 Wondow Object ----------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------------------

            ' -------------------- Page Load ----------------------------------------------

            sbScript.Append("function pload() { " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' ---- Save Values ------------------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemAdd_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least one Invoice No.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Invoice No(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
