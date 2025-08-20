Namespace BuyerEaseBH

    Partial Class TestReportList
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtDtl As DataTable

        Public strOptionID, strPOTnARowID, strPOTypeID, strPOTypeDescr, strTRRowID, strRemoveStatus As String
        Public intDtFormat, intOpenMode, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnTestReport, blnShowCompany, blnShowCustomer, blnShowVendor As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(TestReportList))


            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOTnARowID = Trim(Request("POTnARowID"))     ' Filter Test Reports for the Customer + SKU + Activity
            strPOTypeID = Trim(Request("POType"))
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnTestReport = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041")

            '----- Parse PO Type ----------------------------------------------
            strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            blnShowCompany = Val(strPOTypeID) > 10
            blnShowCustomer = Val(strPOTypeID) < 50
            blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            '------------------------------------------------------------------

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            ' ----- Load Data -------------------------------------------------
            strTRRowID = Trim(Request("hdTRRowID"))
            If Not Page.IsPostBack Then btnSearchGo_ServerClick(sender, e)
            dtDtl = FillData()
            ' --------------------------------------------------------------

            'btnRemove.Attributes.Add("onclick", "return CheckTRSelection('Are you sure to DELETE the selected Test Reports?')")

            Me.Title = strPOTypeDescr & " - Test Report"

        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SetPOItemVisibility(ByVal strPOItemHdrID As String, ByVal intHotStatus As Int16) As Int16
            POFxn = New POClass(HttpContext.Current.Session("CommonFxn"))
            Return POFxn.SetPOItemVisibility(strPOItemHdrID, intHotStatus)
        End Function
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

            strSql = " Select TR.pRowID, TR.POTnARowID, TR.TestDt, TR.ValidUpto, " & _
                " TR.TestReportName, TR.FileExtn, TR.TestStatus, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(TR.FileExtn)),'') As FileIcon, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) As PONO, " & _
                " ISNULL(POHdr.IIPONo,'') As IIPONo, ISNULL(POHdr.pRowID,'') As POID, POHdr.POType," & _
                " ISNULL(POHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                " ISNULL(POHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(co.DisplayName,'') As CompanyName, " & _
                " ISNULL(POHdr.MRTeam,'') As MRTeam, ISNULL(shMR.UserName,'') As MR, " & _
                " ISNULL(POHdr.QRID,'') as QRID, ISNULL(shQR.UserName,'') As QR, " & _
                " ISNULL(POHdr.QPAID,'') as QPAID, ISNULL(shQPA.UserName,'') As QPA, " & _
                " POHdr.ReciptDate, POHdr.BuyerPODt, POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExFactory, " & _
                " POItemDtl.EndDt, POTnA.EstimatedDt As TnATargetDt, POTnA.ActualDt As TnAActualDt, " & _
                " ISNULL(POTnA.ActivityID, '') as ActivityID, ISNULL(gActivity.MainDescr,'') As Activity, ISNULL(gActivity.numVal4,0) As RetnPeriod, " & _
                " ISNULL(POItemHdr.pRowID,'') as POHdrRowID, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, ISNULL(POItemHdr.VendorItemRef,'') As VendorItemRef, " & _
                " ISNULL(POItemDtl.pRowID,'') as PODtlRowID, ISNULL(POItemDtl.ItemID,'') as ItemID, POItemDtl.OrderQty, " & _
                " ISNULL(POItemDtl.ColorID,''), ISNULL(genClr.MainDescr,'') As ColorDescrDtl, " & _
                " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(POItemHdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(DtlItm.ItemDescr,'') As ItemDescr, " & _
                " DateDiff( d, TR.ValidUpto, getdate()) As TestExpired, 0 As recDirty, 0 As RemoveFlag , " & _
                " ISNULL(TR.FilePathID,'') As FilePathID " & _
                " From POTnATesting TR " & _
                " Inner Join POTnA on POTnA.pRowID = TR.POTnARowID " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.PoItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner join SubTeamHeader shMR ON shMR.pRowID = POHdr.MRTeam " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left Join AssoHeader co on co.pRowID = POHdr.CompanyID " & _
                " Inner Join GenMst gActivity On gActivity.pGenRowID = POTnA.ActivityID " & _
                " Left join SubTeamHeader shQR ON shQR.pRowID = POHdr.QRID " & _
                " Left join SubTeamHeader shQPA ON shQPA.pRowID = POHdr.QPAID " & _
                " Left Join ItemMst DtlItm On DtlItm.pRowID = POItemDtl.ItemID " & _
                " Left join GenMst genClr On genClr.pGenRowID = POItemDtl.ColorID And genClr.GenID = '010' " & _
                " Where 1=1 "

            ' -- Filter for PO TnA Row -------------------------------
            strSql &= " And POHdr.CustomerID + POItemDtl.ItemID + POTnA.ActivityID " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " + ISNULL(POHdr.VendorID,'') ", "") & _
                "           in (Select Top 1 PO1.CustomerID + Dtl1.ItemID + POTnA1.ActivityID " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " + ISNULL(PO1.VendorID,'') ", "") & _
                "               From POTnA POTnA1 " & _
                "               Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                "               Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                "               Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                "               Where PO1.CustomerID = POHdr.CustomerID " & _
                "               " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                "                       And Dtl1.ItemID = POItemDtl.ItemID " & _
                "                       And POTnA1.ActivityID = POTnA.ActivityID " & _
                "                       And POTnA1.pRowID = '" & Trim(strPOTnARowID) & "' ) "
            ' --------------------------------------------------------

            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And POHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
            End If

            If Trim(strList) <> "" Then strSql &= " And TR.pRowID  in (" & strList & ")"

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)
                strSql &= " And (TR.TestReportName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(POHdr.BuyerPONo,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(POHdr.IIPONo,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(POHdr.pRowID,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(POHdr.pRowID,'') Like '%" & FrontObject.PadZeros(strValue, 3) & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') Like '%" & Replace(strValue, "'", "''") & "%'  " & _
                    " Or ISNULL(POHdr.MRTeam,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(shQR.UserName,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(shQPA.UserName,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(POItemHdr.CustomerItemRef,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(POItemHdr.VendorItemRef,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " Or ISNULL(genClr.MainDescr,'') Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    " ) "
            End If
            ' --------------------------------------------------------
            strSql &= "Order By TR.pRowID Desc "
            ' --------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            FillData = Dataset.Tables(0)
            intMode = IIf(blnTestReport, 2, 0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------

        End Function

        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j As Integer
            Dim strValue, strValue1, strAnchorEntry As String
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' ---------------- Heading -----------------------------------------------------------------
            ' Row 1
            Response.Write("<tr class='silver SmallCaps'>")

            ' Testing - Status, Report, TestDate, ValidUpto
            Response.Write("<td colspan='4' rowspan='2' nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Test Report</td>")
            Response.Write("<td colspan='2' nowrap align='center' valign='middle' class='BorderBottomWhite BorderRightWhite questext2 Bold'>Reference</td>")
            Response.Write("<td colspan='3' nowrap align='center' valign='middle' class='BorderBottomWhite BorderRightWhite questext2 Bold'>Item</td>")
            Response.Write("<td colspan='7' nowrap align='center' valign='middle' class='BorderBottomWhite questext2 Bold'>" & CommonFxn.CodeGenerationLogic.GetFieldCaption(IIf(Val(strPOTypeID) > 50, "76~31-01", "76~21-01")) & "</td>")

            If blnTestReport Then
                Response.Write("<td rowspan='2' valign='middle' align='center' class='BorderLeftWhite questext2 Bold'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick=SetArrayNValueByID('chkRemove','chk',this.checked,'hdCheckboxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            ' Row 2
            Response.Write("<tr class='silver'>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>" & IIf(blnShowCustomer, "Customer", "Company") & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Activity</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Item Code</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Description</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Quantity</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>PO No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>PO Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>M R</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Q R</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Q P A</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>" & IIf(blnShowVendor, "Vendor", "Company") & "</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderRightWhite questext2 Bold'>Delivery Target</td>")

            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                ' strAnchorEntry = "javascript:CallForm(" & Chr(34) & "TRE" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("POTnARowID")) & Chr(34) & ")"
                strAnchorEntry = "javascript:jsCallMasterForm(" & Chr(34) & "TESTRE" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtDtl.Rows(j).Item("POTnARowID")) & Chr(34) & ", " & Chr(34) & strOptionID & Chr(34) & ");"
                Response.Write("<tr>")

                ' Status Icon
                Response.Write("<td nowrap width='1%' align='left' valign='top' class='BorderLeft BorderRight BorderBottom XXSmall'>")
                Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(IIf(dtDtl.Rows(j).Item("TestStatus") = 1, FrontCommon.IconInfoTypeEnum.CrossBlue, FrontCommon.IconInfoTypeEnum.AcceptIcon)) & "' />")
                If dtDtl.Rows(j).Item("TestExpired") > 0 Then Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(FrontCommon.IconInfoTypeEnum.AlertIcon) & "' />")
                Response.Write("</td>")

                ' Test Report
                Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                If Trim(dtDtl.Rows(j).Item("FileExtn")) <> "" Then
                    If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                    Else
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/file.gif"
                    End If
                    'strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/TestReport/" & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("FileExtn"))

                    ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
                    ' Added by Mohit on 24 Jun 2015 for Indian Inc
                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                        "DownloadFile.aspx?FileName=Output/TestReport/" & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("FileExtn")) & "&PathToken=" & _
                        Trim(dtDtl.Rows(j).Item("FilePathID"))

                    Response.Write("<img style='CURSOR: pointer' alt='View Test Report' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")' />")
                Else
                    Response.Write("&nbsp;")
                End If

                ' Test Date
                Response.Write("<td align='Left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TestDT"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Valid Upto
                Response.Write("<td align='Left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions' href='" & strAnchorEntry & "' " & IIf(dtDtl.Rows(j).Item("TestExpired") > 0, "style='color:red'", "") & ">")
                Response.Write(CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ValidUpto"), intDtFormat, True))
                Response.Write("</a>&nbsp;</td>")

                ' Customer
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & IIf(blnShowVendor, Trim(dtDtl.Rows(j).Item("Customer")), Trim(dtDtl.Rows(j).Item("CompanyName"))) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Activity
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                Response.Write("<a class='questions'  href='" & strAnchorEntry & "'>" & Trim(dtDtl.Rows(j).Item("Activity")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Item Ref
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue = IIf(Trim(dtDtl.Rows(j).Item("CustomerItemRef")) <> "", Trim(dtDtl.Rows(j).Item("CustomerItemRef")), Trim(dtDtl.Rows(j).Item("ItemNo")))
                Else
                    strValue = IIf(Trim(dtDtl.Rows(j).Item("CustomerItemRef")) <> "", Trim(dtDtl.Rows(j).Item("CustomerItemRef")), FrontObject.removeZeros(Trim(dtDtl.Rows(j).Item("ItemNo")), 2))
                End If
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                ' Response.Write("<a href=javascript:CallForm('POI','" & dtDtl.Rows(j).Item("POID") & "','" & dtDtl.Rows(j).Item("POHdrRowID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('POI','" & dtDtl.Rows(j).Item("POID") & "','" & dtDtl.Rows(j).Item("POHdrRowID") & "','301015000') class='questions'>")

                Response.Write(strValue)
                Response.Write("</a>&nbsp;</td>")

                ' Item Description
                strValue = IIf(Trim(dtDtl.Rows(j).Item("CustomerItemDescr")) <> "", Trim(dtDtl.Rows(j).Item("CustomerItemDescr")), Trim(dtDtl.Rows(j).Item("ItemDescr")))
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom XXSmall'>")
                ' Response.Write("<a href=javascript:CallForm('POI','" & dtDtl.Rows(j).Item("POID") & "','" & dtDtl.Rows(j).Item("POHdrRowID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('POI','" & dtDtl.Rows(j).Item("POID") & "','" & dtDtl.Rows(j).Item("POHdrRowID") & "','301015000') class='questions'>")
                Response.Write(Replace(Replace(Trim(strValue), Chr(10), ""), Chr(13), "<br />"))
                Response.Write("</a>&nbsp;</td>")

                ' Qty
                Response.Write("<td align='right' valign='top' class='BorderRight BorderBottom XXSmall'>")
                ' Response.Write("<a href=javascript:CallForm('POI','" & dtDtl.Rows(j).Item("POID") & "','" & dtDtl.Rows(j).Item("POHdrRowID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('POI','" & dtDtl.Rows(j).Item("POID") & "','" & dtDtl.Rows(j).Item("POHdrRowID") & "','301015000') class='questions'>")
                Response.Write(Format(dtDtl.Rows(j).Item("OrderQty"), "###"))
                Response.Write("</a>&nbsp;</td>")

                ' PO No.
                strValue = IIf(Trim(dtDtl.Rows(j).Item("PONO")) <> "", Trim(dtDtl.Rows(j).Item("PONO")), Trim(dtDtl.Rows(j).Item("IIPONO")))
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                ' Response.Write("<a href=javascript:CallForm('BPO','" & dtDtl.Rows(j).Item("POID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('BPO','" & dtDtl.Rows(j).Item("POID") & "','301015000') class='questions'>")
                Response.Write(strValue)
                Response.Write("</a>&nbsp;</td>")

                ' PO Date
                If Not IsDBNull(dtDtl.Rows(j).Item("BuyerPODt")) Then
                    strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("BuyerPODt"), intDtFormat, True)
                Else
                    strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ReciptDate"), intDtFormat, True)
                End If
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                ' Response.Write("<a href=javascript:CallForm('BPO','" & dtDtl.Rows(j).Item("POID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('BPO','" & dtDtl.Rows(j).Item("POID") & "','301015000') class='questions'>")
                Response.Write(strValue)
                Response.Write("</a>&nbsp;</td>")

                ' Team MR
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                ' Response.Write("<a href=javascript:CallForm('BPO','" & dtDtl.Rows(j).Item("POID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('BPO','" & dtDtl.Rows(j).Item("POID") & "','301015000') class='questions'>")
                Response.Write(Trim(dtDtl.Rows(j).Item("MR")))
                Response.Write("</a>&nbsp;</td>")

                ' Team QR
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                ' Response.Write("<a href=javascript:CallForm('BPO','" & dtDtl.Rows(j).Item("POID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('BPO','" & dtDtl.Rows(j).Item("POID") & "','301015000') class='questions'>")
                Response.Write(Trim(dtDtl.Rows(j).Item("QR")))
                Response.Write("</a>&nbsp;</td>")

                ' Team QPA
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                ' Response.Write("<a href=javascript:CallForm('BPO','" & dtDtl.Rows(j).Item("POID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('BPO','" & dtDtl.Rows(j).Item("POID") & "','301015000') class='questions'>")
                Response.Write(Trim(dtDtl.Rows(j).Item("QPA")))
                Response.Write("</a>&nbsp;</td>")

                ' Vendor
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                'Response.Write("<a href=javascript:CallForm('BPO','" & dtDtl.Rows(j).Item("POID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('BPO','" & dtDtl.Rows(j).Item("POID") & "','301015000') class='questions'>")
                Response.Write("" & IIf(blnShowVendor, Trim(dtDtl.Rows(j).Item("Vendor")), Trim(dtDtl.Rows(j).Item("CompanyName"))) & "")
                Response.Write("</a>&nbsp;</td>")

                ' Delivery Target Date
                If Not IsDBNull(dtDtl.Rows(j).Item("EndDt")) Then
                    strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("EndDt"), intDtFormat, True)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("ExFactory")) Then
                    strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ExFactory"), intDtFormat, True)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("ConfirmDelDt")) Then
                    strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ConfirmDelDt"), intDtFormat, True)
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("DeliveryDt")) Then
                    strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("DeliveryDt"), intDtFormat, True)
                Else
                    strValue = ""
                End If
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom'>")
                'Response.Write("<a href=javascript:CallForm('BPO','" & dtDtl.Rows(j).Item("POID") & "') class='questions'>")
                Response.Write("<a href=javascript:jsCallMasterForm('BPO','" & dtDtl.Rows(j).Item("POID") & "','301015000') class='questions'>")
                Response.Write(strValue)
                Response.Write("</a>&nbsp;</td>")

                If blnTestReport Then
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>&nbsp;")
                    Response.Write("<input type='checkbox' name='chkRemove_" & j & "' id='chkRemove_" & j & "' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                    Response.Write("&nbsp;</td>")
                End If
                Response.Write("</tr>")
            Next

            Response.Write("<tr><td class='FourPX' colspan='" & (16 + IIf(blnTestReport, 1, 0)) & "'></td></tr>")
            Response.Write("</table>")
            Response.Write("<input type='hidden' id='hdCheckboxCount' name='hdCheckboxCount' value='" & dtDtl.Rows.Count & "' />")
            'btnRemove.Visible = blnTestReport
        End Sub
#End Region

#Region " Delete Test Reports "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i As Integer
            Dim arrCheck() As String
            Dim blnDeleted As Boolean
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                blnDeleted = POFxn.RemoveTestReport(arrCheck(i))
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(blnDeleted, 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
            Next
            dtDtl = FillData()
        End Sub
        'Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
        '    Dim i As Integer
        '    Dim strTemp, arrCheck() As String
        '    Dim blnDeleted As Boolean

        '    strTemp = Trim(Request("chkRemove"))
        '    If Trim(strTemp) = "" Then Exit Sub
        '    arrCheck = Split(strTemp, ",")

        '    For i = 0 To arrCheck.Length - 1
        '        blnDeleted = POFxn.RemoveTestReport(arrCheck(i))
        '        strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
        '            & IIf(blnDeleted, 1, 0) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
        '    Next
        '    dtDtl = FillData()
        'End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX -------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TestReportList,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ---------------------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('TESTREPORTLIST', TestReportList, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ---------------------------------------------------------------------- 
            sbScript.Append("function pload(){ " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append(" }")

            '--------- Global Variable Intialization for C1 Wondow Object ----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '--------- Save Values -------------------------------------------------
            sbScript.Append("function BulkAction() {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckboxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemove_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemove_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE user.'); return; " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to DELETE the selected Test Report(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
