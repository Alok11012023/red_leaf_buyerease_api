Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class PIEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public dtHdr, dtFormConfig, dtItem As DataTable
        Public DataSet As DataSet
        Public dr(), Ndr As DataRow

        Public strOptionID, strPIHdrID, strPOHdrID, strRemoveStatus, strQry, strCommunityID, strValue, strNewValue, sPIHdrID As String
        Public strAuditLog, strsql, strParam, strVal, strPOTypeID, strPOTypeDescr, strCaptionConfigPrefix, strSearchPageForString As String

        Public intDtFormat, intMode, intCloseMe, intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnRefresh, blnDelete As Boolean
        Public blnShowCommercialInfo, blnShowCustomer, blnShowVendor, IsPOApprovalEnabled, IsPINOEnabled As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strPIHdrID = Trim(Request("PIHdrID"))
            strPOHdrID = Trim(Request("pRowID"))


            Dim dataset1 As DataSet = New DataSet()
            If strPOHdrID Is Nothing Or strPOHdrID = "" Then
                strQry = "select pRowID FROM POHdr where PIHdrID ='" + strPIHdrID + "'"
                dataset1 = CommonFxn.GetData(strQry)
                If dataset1.Tables(0).Rows.Count > 0 Then
                    strPOHdrID = dataset1.Tables(0).Rows(0)(0).ToString
                End If
            End If


            intMode = Val(Request("intMode"))
            strCommunityID = Trim(Request("CommunityID"))

            If Trim(Request("hdPIHdrID")) <> "" Then strPIHdrID = Trim(Request("hdPIHdrID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)

            '--------------------------- Check PI No Is Applicable or Not By Amit Tiwari On 02-Dec-2014 ---------------------------------------
            IsPINOEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~90")) > 0

            If IsPINOEnabled Then
                'sPIHdrID = FrontObject.GenerateNewPIHdrID("POHdr", "PIHdrID")
                If Not CommonFxn.CodeGenerationLogic.GenerateNumber("91", strPOHdrID) Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Generate " & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~91~91")) & "!!")
                    Exit Sub
                End If
            End If

            ' ----- Work on Paging ---------------------------------------------
            strSearchPageForString = Trim(Request("hdSearchPageForString"))
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            If Not PIHeader_LoadData() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            ErrorCode2Msg()

            btnSubmit.Attributes.Add("onclick", "return PIHeader_OnSave()")
            btnDelete.Attributes.Add("onclick", "return confirm('Are you sure to Delete the Proforma Invoice?')")
            btnPrint.Attributes.Add("onclick", "return OpenReport()")

            cboDepartment.Attributes.Add("onChange", "javascript:SetComboBoxByID('" & cboDepartment.ClientID & "'," & Chr(34) & "hdDepartment" & Chr(34) & ")")
            cboBuyer.Attributes.Add("onChange", "javascript:SetComboBoxByID('" & cboBuyer.ClientID & "'," & Chr(34) & "hdBuyer" & Chr(34) & ")")
            cboSeason.Attributes.Add("onChange", "javascript:SetComboBoxByID('" & cboSeason.ClientID & "'," & Chr(34) & "hdSeason" & Chr(34) & ")")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Performa Invoice"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("PIEntry")
            BuildClientSideScript()
        End Sub

#Region " Form Config - Collapsible Panel "
        <System.Web.Services.WebMethod()> _
        Public Shared Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            Dim CommonFxn As CommonLayer.Common
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region

#Region " PI Header "
        Private Function PIHeader_LoadData() As Boolean

            '======== Load Query ==========================================================================
            '-------- Load Header ---------------------------------------------
            strQry = "SELECT TOP 1 POHdr.pRowID, CONVERT(INT, POHdr.POType) As POTypeID, POHdr.Status, POHdr.IIPONo, POHdr.BuyerPODt, " & _
                    " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                    " " & _
                    " POHdr.POVerifiedON, POHdr.PIReceivedON As PIReceivedON, ISNULL(POHdr.PIHdrID,'') AS PIHdrID, ISNULL(POHdr.PINO,'') AS PINO, " & _
                    " POHdr.PIDate As PIDate, POHdr.PIModifiedON, POHdr.PISentON, " & _
                    " ISNULL(AssoVendor.pRowID, '') as VendorBankID, ISNULL(AssoVendor.Name, '') as VendorBank, " & _
                    " " & _
                    " POHdr.CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                    " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                    " ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(GenDept.MainDescr,'') as Department, " & _
                    " POHdr.VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                    " ISNULL(POHdr.CompanyID,'') As CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                    " ISNULL(POHdr.SeasonID,'') as SeasonID, ISNULL(GenSea.MainDescr, '') as SeasonDescr, "

            strQry &= " " & POFxn.GetUserInPOTeamCount("0,1,2,5,12") & " As TeamMode, "

            strQry &= " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                    " FROM POHdr " & _
                    " INNER JOIN AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                    " INNER JOIN AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                    " LEFT JOIN AssoHeader Co On Co.pRowID = POHdr.CompanyID " & _
                    " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                    " LEFT JOIN AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                    " LEFT JOIN GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                    " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                    " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                    " Left Join AssoAddress AssoVendor on AssoVendor.AddrType = 35 AND AssoVendor.pRowID = POHdr.VendorBankID " & _
                    " Where 1=1 "
            If Trim(strPIHdrID) <> "" Then
                strQry &= " AND POHdr.PIHdrID =  '" & Trim(strPIHdrID) & "' "
            Else : strQry &= " AND POHdr.pRowID =  '" & Trim(strPOHdrID) & "' "
            End If
            '------------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            If DataSet.Tables.Count > 0 Then dtHdr = DataSet.Tables(0)
            '==============================================================================================

            strPIHdrID = Trim(dtHdr.Rows(0).Item("PIHdrID"))
            If Trim(strPIHdrID) <> "" Then
                If IsDBNull(dtHdr.Rows(0).Item("PIReceivedON")) Then dtHdr.Rows(0).Item("PIReceivedON") = DateTime.Now
                If IsDBNull(dtHdr.Rows(0).Item("PIDate")) Then dtHdr.Rows(0).Item("PIDate") = DateTime.Now
            End If

            If Not IsPostBack Then
                FrontObject.FillCustomerDepartment(cboDepartment, dtHdr.Rows(0).Item("CustomerID"), "[All]")

                strQry = ""
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~14")) = 1 Then
                    strQry = "ac.pRowID in (Select acr.AssoContactID From AssoContactRoles acr " & _
                        " Where acr.AssoID = ac.AssoID And acr.AssoContactID = ac.pRowID  And acr.RoleID = '01' " & _
                        " And acr.AssoDeptID " & IIf(Trim(dtHdr.Rows(0).Item("DeptID")) = "", " is null ", " = '" & dtHdr.Rows(0).Item("DeptID") & "'") & " ) "
                End If

                FrontObject.FillAssociateContact(cboBuyer, "01", dtHdr.Rows(0).Item("CustomerID"), "[All]", dtHdr.Rows(0).Item("BuyerID"), strQry)

                FrontObject.FillGenDef(cboSeason, "005", "", "", "[All]")
            End If

            '----- Set Dropdown -----------------------------------------------
            FrontObject.FindDropDown(cboDepartment, Trim(dtHdr.Rows(0).Item("DeptID")))
            FrontObject.FindDropDown(cboBuyer, Trim(dtHdr.Rows(0).Item("BuyerID")))
            FrontObject.FindDropDown(cboSeason, Trim(dtHdr.Rows(0).Item("SeasonID")))
            '------------------------------------------------------------------

            '----- Parse PO Type ----------------------------------------------
            'strPOTypeID = dtHdr.Rows(0).Item("POType")
            'strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID)
            'blnShowCustomer = Val(strPOTypeID) < 50
            'blnShowVendor = Val(strPOTypeID) < 10 Or Val(strPOTypeID) > 40
            strCaptionConfigPrefix = "76~21~"
            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0
            '------------------------------------------------------------------

            '----- Check Mode -------------------------------------------------
            blnDelete = False
            If (Val(dtHdr.Rows(0).Item("Status")) >= 50 And Val(dtHdr.Rows(0).Item("Status")) < 70) Or dtHdr.Rows(0).Item("TeamMode") < 1 Then       ' 50 - Cancelled, 65 - Closed, 70 - Approved
                intMode = 0
            Else
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & IIf(Trim(strPIHdrID) = "", "001", "011")), 2, 0)
                blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            End If
            '------------------------------------------------------------------
            btnSubmit.Visible = intMode > 0
            btnDelete.Visible = intMode > 0 And blnDelete And Trim(strPIHdrID) <> ""
            btnPrint.Visible = Trim(strPIHdrID) <> ""

            cboDepartment.Visible = intMode > 0 And cboDepartment.Items.Count > 1 'And Trim(dtHdr.Rows(0).Item("DeptID")) = ""
            cboBuyer.Visible = intMode > 0 And cboBuyer.Items.Count > 1 'And Trim(dtHdr.Rows(0).Item("BuyerID")) = ""
            cboSeason.Visible = intMode > 0 And cboSeason.Items.Count > 1 'And Trim(dtHdr.Rows(0).Item("SeasonID")) = ""

            '----- Load Item Data ---------------------------------------------
            PIDetails_LoadItem()
            '------------------------------------------------------------------

            Return True
        End Function
        Public Sub PIHeader_DisplayData()

            Response.Write("<table cellpadding='2' cellspacing='0' width='100%' border='0'>")
            Response.Write("<tr height='50px'><td colspan='6'>&nbsp;</td></tr>")

            ' ===== Customer, PI Number, Received ON ============================================================
            Response.Write("<tr height='22px'>")
            ' ----- Customer -----------------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Customer&nbsp;</td>")

            Response.Write("<td nowrap width='78%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdCustomerID' name='hdCustomerID' value='" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "' />")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "CUS" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("CustomerID") & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(Replace(Trim(dtHdr.Rows(0).Item("Customer")), "'", "&#39;") & "</a>&nbsp;")
            Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- PI Number ----------------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;PI Number&nbsp;</td>")

            Response.Write("<td nowrap width='8%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write("<input type='text' id='txtPINo' name='txtPINo' maxLength='100' " _
                           & " " & IIf(intMode > 0, "onblur='CheckValueChange(" & Chr(34) & "PINo" & Chr(34) & ",0)' ", "readonly ") & " " _
                           & " value='" & Replace(Trim(dtHdr.Rows(0).Item("PINo")), "'", "&#39;") & "' " _
                           & " class='InputBorder questext2' style='width:104px' />")
            Response.Write("<input type='hidden' id='hdPINo2' name='hdPINo2' value='" & Replace(Trim(dtHdr.Rows(0).Item("PINo")), "'", "&#39;") & "' />")
            Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- PI Received ON -----------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Received ON&nbsp;</td>")

            Response.Write("<td nowrap width='8%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtPIReceivedOn", "hdPIReceivedOn", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIReceivedOn")), , _
                                                         intMode > 0, True, , , "CheckValueChange(" & Chr(34) & "PIReceivedOn" & Chr(34) & ",11)"))
            Response.Write("<input type='hidden' id='hdPIReceivedOn2' name='hdPIReceivedOn2' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIReceivedOn")) & "' />")
            Response.Write("</td>")
            ' --------------------------------------------------------------
            Response.Write("</tr>")
            ' ===================================================================================================

            ' ===== Vendor, PI Date, Modified ON ================================================================
            Response.Write("<tr height='22px'>")
            ' ----- Vendor -----------------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Vendor&nbsp;</td>")

            Response.Write("<td nowrap width='78%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write("<input type='hidden' id='hdVendorID' name='hdVendorID' value='" & Trim(dtHdr.Rows(0).Item("VendorID")) & "' />")
            Response.Write("<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")' class='AncHomePage'>")
            Response.Write(Replace(Trim(dtHdr.Rows(0).Item("Vendor")), "'", "&#39;") & "</a>&nbsp;")
            Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- PI Date ------------------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;PI Date&nbsp;</td>")

            Response.Write("<td nowrap width='8%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtPIDate", "hdPIDate", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIDate")), , _
                                                         intMode > 0, , , , "CheckValueChange(" & Chr(34) & "PIDate" & Chr(34) & ",12)"))
            Response.Write("<input type='hidden' id='hdPIDate2' name='hdPIDate2' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIDate")) & "' />")
            Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- PI Modified ON -----------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Modified ON&nbsp;</td>")

            Response.Write("<td nowrap width='8%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtPIModified", "hdPIModified", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIModifiedON")), , _
                                                         intMode > 0, , , , "CheckValueChange(" & Chr(34) & "PIModified" & Chr(34) & ",13)"))
            Response.Write("<input type='hidden' id='hdPIModified2' name='hdPIModified2' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PIModifiedON")) & "' />")
            Response.Write("</td>")
            ' --------------------------------------------------------------
            Response.Write("</tr>")
            ' ===================================================================================================

            ' ===== Vendor's Bank, _________, & Sent ON =====================================================
            Response.Write("<tr height='22px'>")
            ' ----- Vendor's Bank -----------------------------------------------
            strValue = "ShowHelpObject(this, " & Chr(34) & "Always" & Chr(34) & ", " & Chr(34) & "OnMouseOver" & Chr(34) & ", " _
                    & " " & "true" & ", " & Chr(34) & "imgHelpBank" & Chr(34) & ", " & Chr(34) & "imgHelpBank" & Chr(34) & ", ##SHOW##)"
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "VEN" & Chr(34) & "," & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & "," & Chr(34) & "#Address" & Chr(34) & ")' class='questions'>")
            Response.Write("Vendor's Bank</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap width='78%' class='BorderRight BorderBottom questext2' valign='middle' " _
                        & "onmouseover='" & Replace(strValue, "##SHOW##", "true") & "' onmouseout='" & Replace(strValue, "##SHOW##", "false") & "'>")
            Response.Write("<input type='hidden' id='hdBank' name='hdBank' value='" & Trim(dtHdr.Rows(0).Item("VendorBankID")) & "' />")
            Response.Write("<input type='hidden' id='hdBank2' name='hdBank2' value='" & Trim(dtHdr.Rows(0).Item("VendorBankID")) & "' />")
            Response.Write("<input type='button' id='btnVendorBank' name='btnVendorBank' onclick='VendorBank_HelpSelected()' style='display:none;' />")
            Response.Write("<input type='text' id='txtBank' name='txtBank' maxLength='100' readonly " _
                           & " value='" & Replace(Trim(dtHdr.Rows(0).Item("VendorBank")), "'", "&#39;") & "' " _
                           & " class='InputNoBorder' style='width:90%' />")

            If intMode > 0 Then
                Response.Write("<img id='imgHelpBank' name ='imgHelpBank' style='cursor: pointer;" & IIf((CommonFxn.User.ScreenType = 0), "visibility:hidden", "") & "' onclick=" & Chr(34) & "VendorBank_OpenHelp()" & Chr(34) & " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/help.gif' />")
            End If
            Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- ______________ ------------------------------------------------
            Response.Write("<td nowrap width='30%' colspan='2' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;</td>")
            ' --------------------------------------------------------------

            ' ----- PI Sent ON ---------------------------------------------
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom questext2' valign='middle'>&nbsp;Sent ON&nbsp;</td>")

            Response.Write("<td nowrap width='8%' class='BorderRight BorderBottom questext2' valign='middle'>")
            Response.Write(FrontObject.GetC1DateTextHTML("txtPISent", "hdPISent", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PISentON")), , _
                                                         intMode > 0, , , , "CheckValueChange(" & Chr(34) & "PISent" & Chr(34) & ",14)"))
            Response.Write("<input type='hidden' id='hdPISent2' name='hdPISent2' value='" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("PISentON")) & "' />")
            Response.Write("</td>")
            ' --------------------------------------------------------------
            Response.Write("</tr>")
            ' ===================================================================================================

            Response.Write("<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
            Response.Write("<table>")
        End Sub
#End Region

#Region " Save And Delete Header Data "
        Private Function UpdatePOHdr(ByVal sPOID As String, ByVal sPIRecON As String, _
                                     ByVal sPINo As String, ByVal sPIDate As String, ByVal sPIModifiedON As String, _
                                    ByVal sPISentON As String, ByVal sVendorBankID As String) As Boolean

            Dim sQry, strNewPIHdrID As String
            Dim bVal, IsPIReceived As Boolean

            IsPIReceived = Trim(sPIRecON) <> ""
            bVal = IsPIReceived AndAlso Trim(sPINo) <> ""

            ' --- Generate PI Header ID ---------------------------------
            strNewPIHdrID = strPIHdrID
            If Trim(strNewPIHdrID) = "" And Not IsPIReceived Then Return True
            If Trim(strNewPIHdrID) = "" Then strNewPIHdrID = FrontObject.GenerateNewPIHdrID("POHdr", "PIHdrID")
            ' -----------------------------------------------------------

            ' ---- Update PI Details ------------------------------------
            sQry = " UPDATE POHdr SET " & _
                "   PIReceivedON = " & CommonFxn.DateCheck.GetStr2DateToSave(sPIRecON) & ", " & _
                "   PINO = " & IIf(bVal, "'" & Replace(sPINo, "'", "''") & "'", "''") & ", " & _
                "   PIDate = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(sPIDate), "null") & ", " & _
                "   PIModifiedON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(sPIModifiedON), "null") & ", " & _
                "   PISentON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(sPISentON), "null") & ", " & _
                "   VendorBankID = " & IIf(Trim(sVendorBankID) <> "", "'" & sVendorBankID & "'", "Null") & ", " & _
                "   PIHdrID = " & IIf(bVal, "'" & Trim(strNewPIHdrID) & "'", "null") & " " & _
                " WHERE 1=1 "
            If Trim(strPIHdrID) <> "" Then
                sQry &= " AND PIHdrID =  '" & Trim(strPIHdrID) & "' "
                If Trim(sPOID) <> "" Then sQry &= " AND pRowID =  '" & Trim(sPOID) & "' "
            Else : sQry &= " AND pRowID =  '" & Trim(strPOHdrID) & "' "
            End If
            If CommonFxn.ExecuteQuery(sQry) < 0 Then Return False
            ' -----------------------------------------------------------

            strPIHdrID = strNewPIHdrID

            Return True
        End Function

        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = PIHeader_GetData()
            If Not blnHdrDirty Then Exit Sub
            ' -------------------------------------------------------------------------

            ' -- Save Data ------------------------------------------------------------
            If Not UpdatePOHdr("", Trim(Request("txtPIReceivedOn")), Trim(Request("txtPINo")), Trim(Request("txtPIDate")), _
                                   Trim(Request("txtPIModified")), Trim(Request("txtPISent")), Trim(Request("hdBank"))) Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Update PI Details!")
                Exit Sub
            End If
            ' ------------------------------Save Item Details  ------------------------------
            ErrorCode2Msg("")
            blnRefresh = True

            PIHeader_LoadData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

        Private Function PIHeader_GetData() As Boolean
            Dim blnDirty As Boolean

            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIReceivedON", Trim(Request("txtPIReceivedOn")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PINO", Trim(Request("txtPINo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIDate", Trim(Request("txtPIDate")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PIModifiedON", Trim(Request("txtPIModified")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "PISentON", Trim(Request("txtPISent")), blnDirty, "D")
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorBankID", Trim(Request("hdBank")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "VendorBank", Trim(Request("txtBank")), blnDirty)

            Return blnDirty
        End Function

        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick

            ' -- Save Data ------------------------------------------------------------
            If Not UpdatePOHdr("", "", "", "", "", "", "") Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Delete PI Details!")
                Exit Sub
            End If
            ' ------------------------------Save Item Details  ------------------------------
            ErrorCode2Msg("")
            blnRefresh = True
            intCloseMe = 1

        End Sub
#End Region

#Region " PI Details "
        Private Function PIDetails_LoadItem() As Boolean

            strQry = " SELECT ROW_NUMBER() OVER(Order By POHdr.pRowID DESC) AS RowNumber, " & _
                " DENSE_RANK() OVER (ORDER BY POHdr.pRowID) AS RowFilter, " & _
                " POHdr.pRowID, ISNULL(POHdr.PIHdrID,'') AS PIHdrID, POHdr.IIPONo, POHdr.Status," & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, ISNULL(POItemHdr.ItemID,'') as SetItemID," & _
                " SetItemNo = (Case When POItemHdr.SRID is Null then ISNULL(Itm.ItemNo, '') Else ISNULL(ItemM.ItemNo,'') End), " & _
                " " & _
                " POItemHdr.pRowID As POItemHdrID, ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, '' As ItemRef, " & _
                " StyleDescr = (Case When lTrim(rTrim(POItemHdr.CustomerItemDescr)) = '' Then ISNULL(Itm.ItemDescr, '') Else POItemHdr.CustomerItemDescr End), " & _
                " ISNULL(genTheme.MainDescr,'') As Theme,  " & _
                " ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr, " & _
                " " & _
                " ISNULL(gdProd.numVal2, 0) As IsColor, ISNULL(POItemHdr.ColorID,'') As SetColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(GenDept.MainDescr,'') as Department, " & _
                " ISNULL(POHdr.SeasonID,'') as SeasonID, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
                " ISNULL(POItemHdr.Qty,0) as Qty, ISNULL(POItemHdr.Price,0) as Price, POItemHdr.DeliveryDt," & _
                " ISNULL(FileNumber,'') As FileNumber, " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " FROM POItemHdr " & _
                " INNER JOIN POHdr On POItemHdr.POID = POHdr.pRowID " & _
                " Left Join ItemMst Itm On Itm.pRowID = POItemHdr.ItemID  " & _
                " Left Join ItemMst ItemM on ItemM.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdProd On gdProd.pGenRowID = Itm.ProdID " & _
                " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                " Left join GenMst On GenMst.pGenRowID = POItemHdr.ColorID And GenMst.GenID = '010' " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " LEFT JOIN AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                " LEFT JOIN GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                " Where 1=1 "
            If Trim(strPIHdrID) <> "" Then
                strQry &= " AND POHdr.PIHdrID =  '" & Trim(strPIHdrID) & "' "
            Else
                strQry &= " AND POHdr.pRowID =  '" & Trim(strPOHdrID) & "' "
            End If

            strQry = " WITH ROW_TABLE AS (" & strQry & ") " & _
               "   SELECT *, (SELECT MAX(RowFilter) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE "
            strQry &= " WHERE 1=1 "

            If Trim(strSearchPageForString) = "" Then
                strQry &= "  AND  RowFilter > " & (intSelectedPage * intPageSize) & " " & _
                        "       AND RowFilter <= " & ((intSelectedPage + 1) * intPageSize) & " "
            Else
                strQry &= " AND BuyerPONo = '" & Trim(Replace(strSearchPageForString, "'", "''")) & "'"
            End If

            strQry &= "   ORDER BY RowFilter  "

            DataSet = CommonFxn.GetData(strQry)
            dtItem = DataSet.Tables(0)

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If dtItem.Rows.Count > 0 Then intTotalPages = Val(dtItem.Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            If Trim(strSearchPageForString) <> "" Then
                Dim drSearchPage() As DataRow

                drSearchPage = dtItem.Select("BuyerPONo = '" & Trim(Replace(strSearchPageForString, "'", "''")) & "'")

                If drSearchPage.Length > 0 Then
                    intSelectedPage = System.Math.DivRem(drSearchPage(0).Item("RowFilter"), intPageSize, intRemainder)
                End If
            End If
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

            Return True
        End Function
        Public Sub PIDetail_DisplayData()
            Dim iVal As Integer

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "PIPODetails")
            Response.Write("<table id='exHdrPIPODetails' name='exHdrPIPODetails' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            '========= Caption =====================================================================
            Response.Write("<tr class='silver' height='24'>")
            ' -- Title ---------------------------------------------------------  
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "PIPODetails" & Chr(34) & ",true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " id='exImgPIPODetails' name='exImgPIPODetails' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='3%' colspan='3' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("<input type='hidden' id='hdPerformaInvoice_PO_AddRowID' name='hdPerformaInvoice_PO_AddRowID' />")
            Response.Write("<input type='hidden' id='hdPerformaInvoice_PO_AddRowDs' name='hdPerformaInvoice_PO_AddRowDs' />")
            Response.Write("<input type='hidden' id='hdPerformaInvoice_PO_SaveDtl' name='hdPerformaInvoice_PO_SaveDtl' />")
            Response.Write("<input type='button' id='btnPerformaInvoice_PO_AddRow' name='btnPerformaInvoice_PO_AddRow' onclick='PerformaInvoice_PO_HelpSelected()' style='width: 0px; height: 0px; display:none' />")

            Response.Write("&nbsp;<a id='PODetails' name='PODetails' class='questext2 Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "PIPODetails" & Chr(34) & ",true)'>")
            Response.Write("PO Details")
            'iVal = Val(dtItem.Rows(0).Item("TotalRecords"))
            If intTotalPages > 0 Then Response.Write(" [" & Format(intTotalPages, "##,##0") & "]")
            Response.Write("</a>&nbsp;")
            Response.Write("</td>")
            '-------------------------------------------------------------------

            ' -- Work on Paging ------------------------------------------------  
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("<td width='92%' colspan='3' nowrap align='center' valign='middle' class='BorderTopSilver questext2 Bold' id='exPIPODetails' name='exPIPODetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            strValue = IIf(btnSubmit.Visible, btnSubmitPaging.ClientID, btnPageReload.ClientID)
            Response.Write("<a href='javascript:GoToPageByID(0, " & intTotalPages & ", " & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "PO No" & Chr(34) & ")' class='AncHomePage XXSmall'>")
            Response.Write("Page: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & " </a>&nbsp;")

            If intTotalPages > 0 Then
                If intSelectedPage > 0 Then
                    Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "PO No." & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px;' />")
                End If

                If intSelectedPage < intTotalPages - 1 Then
                    Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & strValue & Chr(34) & ", " & Chr(34) & "PO No." & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px;' />")
                End If

            End If
            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")
            Response.Write("</td>")
            '-------------------------------------------------------------------

            ' -- Add Button ----------------------------------------------------  
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver' id='exPIPODetails' name='exPIPODetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>&nbsp;")
            If Trim(strPIHdrID) <> "" AndAlso intMode > 0 Then
                Response.Write("&nbsp;<a id='ancPerformaInvoice_PO_Filter' href='javascript:PerformaInvoice_PO_ShowFilterBand(true)' class='AncHomePage'>Add</a>&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>&nbsp;</td>")
            '-------------------------------------------------------------------
            Response.Write("</tr>")
            '=======================================================================================

            '================= PO Details ==========================================================
            Response.Write("<tr id='exPIPODetails' name='exPIPODetails' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='12' width='100%' nowrap align='Left' valign='middle' class=''>")
            Response.Write("<table id='PerformaInvoice_PO_Table' name='PerformaInvoice_PO_Table' cellspacing='0' cellpadding='2' width='100%' border='0'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='12' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '=======================================================================================
        End Sub
#End Region

#Region " Save PO Details "
        <System.Web.Services.WebMethod()> _
        Public Shared Function UpdatePO_GetPOItemDetails(ByVal iRowIndex As Integer, ByVal sPOID As String, ByVal sPIHdrID As String, _
                                     ByVal sPIRecON As String, ByVal sPINo As String, ByVal sPIDate As String, ByVal sPIModifiedON As String, _
                                    ByVal sPISentON As String, ByVal sVendorBankID As String) As String

            If iRowIndex < 1 OrElse Trim(sPIHdrID) = "" OrElse Trim(sPOID) = "" Then Return ""

            Dim sQry, sItemRef, sRtnVal, sSep As String
            Dim bVal, IsPIReceived, IsPOApprovalEnabled As Boolean
            Dim DataSet As DataSet
            Dim dtItem As DataTable
            Dim CommonFxn As CommonLayer.Common
            Dim FrontObject As FrontCommon

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            IsPIReceived = Trim(sPIRecON) <> ""
            bVal = IsPIReceived AndAlso Trim(sPINo) <> ""

            IsPOApprovalEnabled = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~08")) > 0

            ' ---- Update PI Details ------------------------------------
            sQry = " UPDATE POHdr SET " & _
                "   PIReceivedON = " & CommonFxn.DateCheck.GetStr2DateToSave(sPIRecON) & ", " & _
                "   PINO = " & IIf(bVal, "'" & Replace(sPINo, "'", "''") & "'", "''") & ", " & _
                "   PIDate = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(sPIDate), "null") & ", " & _
                "   PIModifiedON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(sPIModifiedON), "null") & ", " & _
                "   PISentON = " & IIf(bVal, CommonFxn.DateCheck.GetStr2DateToSave(sPISentON), "null") & ", " & _
                "   VendorBankID = " & IIf(Trim(sVendorBankID) <> "", "'" & sVendorBankID & "'", "Null") & ", " & _
                "   PIHdrID = " & IIf(bVal, "'" & Trim(sPIHdrID) & "'", "null") & " " & _
                " WHERE POHdr.pRowID =  '" & Trim(sPOID) & "' "
            '" WHERE POHdr.PIHdrID =  '" & Trim(sPIHdrID) & "' AND POHdr.pRowID =  '" & Trim(sPOID) & "' "
            If CommonFxn.ExecuteQuery(sQry) < 0 Then Return ""
            If Not bVal Then Return "Done" & "|" & sPOID & "|" & iRowIndex
            ' -----------------------------------------------------------


            ' ---- Load PO Item Details ---------------------------------
            sQry = " SELECT POHdr.pRowID, ISNULL(POHdr.PIHdrID,'') AS PIHdrID, POHdr.IIPONo, POHdr.Status, " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS BuyerPONo, " & _
                " POHdr.BuyerPODt, ISNULL(POItemHdr.ItemID,'') as SetItemID," & _
                " SetItemNo = (Case When POItemHdr.SRID is Null then ISNULL(Itm.ItemNo, '') Else ISNULL(ItemM.ItemNo,'') End), " & _
                " " & _
                " POItemHdr.pRowID As POItemHdrID, ISNULL(POItemHdr.ItemSet,'') As ItemSet, ISNULL(POItemHdr.CustomerItemRef,'') As CustomerItemRef, '' As ItemRef, " & _
                " StyleDescr = (Case When lTrim(rTrim(POItemHdr.CustomerItemDescr)) = '' Then ISNULL(Itm.ItemDescr, '') Else POItemHdr.CustomerItemDescr End), " & _
                " ISNULL(genTheme.MainDescr,'') As Theme,  " & _
                " ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr, " & _
                " " & _
                " ISNULL(gdProd.numVal2, 0) As IsColor, ISNULL(POItemHdr.ColorID,'') As SetColorID, ISNULL(GenMst.MainDescr,'') As ColorDescr, " & _
                " ISNULL(POHdr.BuyerID,'') As BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(POHdr.DeptID,'') As DeptID, ISNULL(GenDept.MainDescr,'') as Department, " & _
                " ISNULL(POHdr.SeasonID,'') as SeasonID, ISNULL(GenSea.MainDescr, '') as SeasonDescr, " & _
                " ISNULL(POItemHdr.Qty,0) as Qty, ISNULL(POItemHdr.Price,0) as Price, POItemHdr.DeliveryDt," & _
                " ISNULL(FileNumber,'') As FileNumber, " & _
                " ISNULL(um.UserName,'') As recUserName, 0 as recDirty " & _
                " FROM POItemHdr " & _
                " INNER JOIN POHdr On POItemHdr.POID = POHdr.pRowID " & _
                " Left Join ItemMst Itm On Itm.pRowID = POItemHdr.ItemID  " & _
                " Left Join ItemMst ItemM on ItemM.pRowID = POItemHdr.ItemID " & _
                " Left join GenMst gdProd On gdProd.pGenRowID = Itm.ProdID " & _
                " Left join GenMst genTheme On genTheme.pGenRowID = Itm.ThemeID And genTheme.GenID = '007' " & _
                " Left join GenMst On GenMst.pGenRowID = POItemHdr.ColorID And GenMst.GenID = '010' " & _
                " Left Join GenMst GenSea On GenSea.pGenRowID = POHdr.SeasonID " & _
                " LEFT JOIN AssoDepartment aDept On aDept.pRowID = POHdr.DeptID " & _
                " LEFT JOIN GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
                " LEFT JOIN AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join UserMaster um On um.pUserID = POHdr.recUser " & _
                " Where POHdr.pRowID =  '" & Trim(sPOID) & "' "

            DataSet = CommonFxn.GetData(sQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return ""
            dtItem = DataSet.Tables(0)
            ' -----------------------------------------------------------

            ' ---- Build PO Item Details --------------------------------
            sRtnVal = "" : sSep = ")COL("
            For iLoop = 0 To dtItem.Rows.Count - 1
                sItemRef = Trim(dtItem.Rows(iLoop).Item("CustomerItemRef"))

                If Trim(sItemRef) = "" Then sItemRef = Trim(dtItem.Rows(iLoop).Item("ItemSet"))
                If Trim(sItemRef) = "" Then sItemRef = FrontObject.removeZeros(dtItem.Rows(iLoop).Item("SetItemNo"), 2)
                '  If Trim(dtItem.Rows(iLoop).Item("ColorDescr")) <> "" Then sItemRef &= " (" & Trim(dtItem.Rows(iLoop).Item("ColorDescr")) & ")"

                sRtnVal &= IIf(Trim(sRtnVal) = "", "", ")ROW(") _
                    & Trim(dtItem.Rows(iLoop).Item("pRowID")) _
                    & sSep & Trim(dtItem.Rows(iLoop).Item("POItemHdrID")) _
                    & sSep & Trim(dtItem.Rows(iLoop).Item("SeasonID")) _
                    & sSep & Replace(Trim(dtItem.Rows(iLoop).Item("SeasonDescr")), "'", "&#039;") _
                    & sSep & Trim(dtItem.Rows(iLoop).Item("DeptID")) _
                    & sSep & Replace(Trim(dtItem.Rows(iLoop).Item("Department")), "'", "&#039;") _
                    & sSep & Trim(dtItem.Rows(iLoop).Item("BuyerID")) _
                    & sSep & Replace(Trim(dtItem.Rows(iLoop).Item("BuyerDescr")), "'", "&#039;") _
                    & sSep & Replace(Trim(dtItem.Rows(iLoop).Item("BuyerPONo")), "'", "&#039;") _
                    & sSep & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("BuyerPODt")) _
                    & sSep & Replace(Trim(sItemRef), "'", "&#039;") _
                    & sSep & Replace(Replace(Trim(dtItem.Rows(iLoop).Item("ItemBriefDescr")), vbCrLf, " "), "'", "&#039;") _
                    & sSep & Val(dtItem.Rows(iLoop).Item("IsColor")) _
                    & sSep & Replace(Trim(dtItem.Rows(iLoop).Item("ColorDescr")), "'", "&#039;") _
                    & sSep & Replace(Trim(dtItem.Rows(iLoop).Item("Theme")), "'", "&#039;") _
                    & sSep & IIf(Val(dtItem.Rows(iLoop).Item("Qty")) > 0, Format(Val(dtItem.Rows(iLoop).Item("Qty")), "#,#0"), "") _
                    & sSep & IIf(Val(dtItem.Rows(iLoop).Item("Price")) > 0, Format(Val(dtItem.Rows(iLoop).Item("Price")), "#,#0.00"), "") _
                    & sSep & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("DeliveryDt")) _
                    & sSep & Replace(Trim(dtItem.Rows(iLoop).Item("FileNumber")), "'", "&#039;") _
                    & sSep & FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled) _
                    & sSep & FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)

            Next
            ' -----------------------------------------------------------

            Return sRtnVal
        End Function
#End Region

#Region " Client Side Script "
        Protected Function PODetails_BuildClientSideScript() As String
            Dim strSomeScript, sItemRef, strStatusIconPath, strStatus As String
            Dim iLoop As Integer
            strSomeScript = "" : strStatusIconPath = "" : strStatus = ""

            ' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("PerformaInvoice_POJS", "Scripts/PerformaInvoice_PO.js")
            strSomeScript &= "PerformaInvoice_PO_setVars(" & intMode & ", " & CommonFxn.User.ScreenType & ", " _
                & " '" & Trim(strOptionID) & "', " & IIf(blnDelete, 1, 0) & ", " _
                & " " & (intSelectedPage * intPageSize) & ", " & intTotalPages & ", '" & Trim(strPIHdrID) & "', " _
                & " '" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "32")) & "', " _
                & " '" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")) & "', " _
                & " '" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "', " _
                & " '" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "21")) & "', " _
                & " '" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption(strCaptionConfigPrefix & "14")) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------
            If Not IsNothing(dtItem) Then
                For iLoop = 0 To dtItem.Rows.Count - 1
                    sItemRef = Trim(dtItem.Rows(iLoop).Item("CustomerItemRef"))

                    If Trim(sItemRef) = "" Then sItemRef = Trim(dtItem.Rows(iLoop).Item("ItemSet"))
                    If Trim(sItemRef) = "" Then sItemRef = FrontObject.removeZeros(dtItem.Rows(iLoop).Item("SetItemNo"), 2)
                    '  If Trim(dtItem.Rows(iLoop).Item("ColorDescr")) <> "" Then sItemRef &= " (" & Trim(dtItem.Rows(iLoop).Item("ColorDescr")) & ")"

                    strStatusIconPath = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon, IsPOApprovalEnabled)
                    strStatus = FrontObject.PurchaseOrderStatus(Val(dtItem.Rows(iLoop).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption, IsPOApprovalEnabled)

                    ' -- Put Row Data -----------------------------------------------
                    strSomeScript &= "PerformaInvoice_PO_addItem( '" & Trim(dtItem.Rows(iLoop).Item("pRowID")) & "'," _
                        & "'" & Trim(dtItem.Rows(iLoop).Item("POItemHdrID")) & "'," _
                        & "'" & Trim(dtItem.Rows(iLoop).Item("SeasonID")) & "'," _
                        & "'" & Replace(Trim(dtItem.Rows(iLoop).Item("SeasonDescr")), "'", "&#039;") & "'," _
                        & "'" & Trim(dtItem.Rows(iLoop).Item("DeptID")) & "'," _
                        & "'" & Replace(Trim(dtItem.Rows(iLoop).Item("Department")), "'", "&#039;") & "'," _
                        & "'" & Trim(dtItem.Rows(iLoop).Item("BuyerID")) & "'," _
                        & "'" & Replace(Trim(dtItem.Rows(iLoop).Item("BuyerDescr")), "'", "&#039;") & "'," _
                        & "'" & Replace(Trim(dtItem.Rows(iLoop).Item("BuyerPONo")), "'", "&#039;") & "'," _
                        & "'" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("BuyerPODt")) & "'," _
                        & "'" & Replace(Trim(sItemRef), "'", "&#039;") & "'," _
                        & "'" & Replace(Replace(Trim(dtItem.Rows(iLoop).Item("ItemBriefDescr")), vbCrLf, " "), "'", "&#039;") & "'," _
                        & "" & Val(dtItem.Rows(iLoop).Item("IsColor")) & "," _
                        & "'" & Replace(Trim(dtItem.Rows(iLoop).Item("ColorDescr")), "'", "&#039;") & "'," _
                        & "'" & Replace(Trim(dtItem.Rows(iLoop).Item("Theme")), "'", "&#039;") & "'," _
                        & "'" & IIf(Val(dtItem.Rows(iLoop).Item("Qty")) > 0, Format(Val(dtItem.Rows(iLoop).Item("Qty")), "#,#0"), "") & "'," _
                        & "'" & IIf(Val(dtItem.Rows(iLoop).Item("Price")) > 0, Format(Val(dtItem.Rows(iLoop).Item("Price")), "#,#0.00"), "") & "'," _
                        & "'" & CommonFxn.DateCheck.DateToString(dtItem.Rows(iLoop).Item("DeliveryDt")) & "'," _
                        & "'" & Replace(Trim(dtItem.Rows(iLoop).Item("FileNumber")), "'", "&#039;") & "'," _
                        & "'" & strStatusIconPath & "'," _
                        & "'" & strStatus & "');" & vbNewLine
                    ' ---------------------------------------------------------------
                Next
            End If
            ' ----------------------------------------------------------------------------------------------

            ' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "PerformaInvoice_PO_ShowColoumns();" & vbNewLine
            'strSomeScript &= "PerformaInvoice_PO_SetIndex(PerformaInvoice_PO_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", " " & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", " " & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('PIENTRY', PageMethods, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ---------------------------------------------------------------------- 

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            sbScript.Append(" _gsBtnSubmit = '" & btnSubmit.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- PO --------------------------------------------------------------
            sbScript.Append(PODetails_BuildClientSideScript())
            ' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If blnRefresh Then sbScript.Append("Form_RefreshParent();" & vbNewLine)
            If intCloseMe = 1 Then sbScript.Append("CloseME();" & vbNewLine)

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If

            If Not Page.IsPostBack Then
                sbScript.Append("jsSetWindowPosition(940, screen.availheight - 20, true);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class


End Namespace
