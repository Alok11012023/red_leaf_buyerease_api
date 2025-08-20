Imports ReportControl = BuyerEaseBH.UserControl_ReportUserControl
Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class CustomerDashboard
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public ds As DataSet
        Public dsCustomer As DataSet
        Public dtFormConfig, dtvendor As DataTable
        Public drPreCS() As DataRow
        Public strUserParam, strQry, strFormID, str As String
        Public intDtFormat, iBoxCount As Integer
        Dim blnSync As Boolean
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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            'Ajax.Utility.RegisterTypeForAjax(GetType(VendorDashboard))
            'CommonFxn = Session("CommonFxn")
            'FrontObject = New FrontCommon(CommonFxn)
            'cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            'Me.Title = "Welcome to " & Trim(CommonFxn.SystemValues.Item("ProductName")) & " - a Tool to simplify buying process"

            'strFormID = "BUYEREASEDASHBOARD"

            'strUserParam = Trim(Request("param"))
            'str = Request.RawUrl
            'If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
            '    Session("CommonFxn") = CommonFxn
            '    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            '    Exit Sub
            'End If

            'If CommonFxn.User.UserPreferences.Item("ReportOnly") > 0 Then
            '    Response.Redirect("DashboardNav.aspx?LinkType=O&LinkID=401060000")
            '    ' document.all.ifrBody.src = 'Reports/MoreReportMenu.aspx?OptionID=401060000&param=&OpenMode=1';
            '    Exit Sub
            'End If

            'If CommonFxn.User.LoggedIn Then
            '    FrontObject.MakeC1Menu(C1MainMenu, strUserParam)
            'End If

            '' Is Offline Inspection Enable
            'blnSync = CommonFxn.GetOption("301021030") AndAlso Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~68")) > 0

        End Sub
        Private Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles MyBase.PreRender
            dtFormConfig = FrontObject.GetFormConfig(strFormID)
            BuildClientSideScript()

        End Sub
        Private Sub ancLogout_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ancLogout.ServerClick
            FrontObject.LogmeOUT(True)
        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function ChangeDashboardView(ByVal int0DashboardView As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ChangeDashboardView = IIf(CommonFxn.User.DashboardView = int0DashboardView, 1, 0)
            CommonFxn.User.DashboardView = int0DashboardView

            'Different CSS For Different DashBoard-----------------By Deepak(31 Dec 2014)
            CommonFxn.User.CommunityStyleSheet = IIf(int0DashboardView > 0, CommonFxn.User.StyleSheetWebPath & "/Styles1.css", CommonFxn.User.StyleSheetWebPath & "/Styles.css")
            'Different CSS For Different DashBoard-----------------By Deepak(31 Dec 2014)

            CommonFxn.ExecuteQuery("Update UserMaster set DashboardView = " & int0DashboardView & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            HttpContext.Current.Session("CommonFxn") = CommonFxn
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function SelectDashboardModule(ByVal str0ModuleID As String, ByVal str0ModuleDs As String) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            CommonFxn.User.ModuleID = str0ModuleID
            CommonFxn.User.ModuleDs = str0ModuleDs
            HttpContext.Current.Session("CommonFxn") = CommonFxn
        End Function
#End Region
#End Region

#Region " Center Spread "
        Public Sub DisplayCenterSpread()
            If CommonFxn.User.DashboardView > 0 And Val(CommonFxn.SystemValues.Item("Version")) > 2 And Trim(CommonFxn.User.ModuleID) <> "" Then
                DisplayCenterSpreadModularFeatureList()
                Exit Sub
            End If

            ' ===== Center Spread ==========================================
            Response.Write("<table width='100%' border='0' cellpadding='3' cellspacing='0'>")
            ' ----- Left Panel - Quick Link & File Cabinet -----------------
            Response.Write("<tr>")
            Response.Write("<td width='185px' valign='top' align='left'>")
            LoadQuickLink()
            LoadFileCabinet()
            Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- Center Panel - Dashboard -------------------------------
            Response.Write("<td valign='top' align='center'>")


            Vendorfunction(strUserParam)

            'If CommonFxn.User.DashboardView > 0 And Val(CommonFxn.SystemValues.Item("Version")) > 2 Then
            '    If Trim(CommonFxn.User.ModuleID) <> "" Then
            '        DisplayCenterSpreadModularFeatureList()
            '    Else
            '        DisplayCenterSpreadModular()
            '    End If
            'Else
            '    LoadCenterSpread()
            'End If
            Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- Right Panel - Alerts -----------------------------------
            Response.Write("<td width='1px' valign='top' align='left'>")
            Response.Write("<img id='imgVerticalLimits' src='sysImages/blank.gif' width='1px' height='280px' alt='' /></td>")
            Response.Write("<td width='1%' valign='top' align='right'>")
            LoadAttention()
            LoadAlertsNExceptions()
            Response.Write("</td>")
            ' --------------------------------------------------------------
            Response.Write("</tr>")
            Response.Write("</table>")
            ' ==============================================================

        End Sub
#End Region

#Region " Modular Dashboard "
        Public Sub GetModularDashboard()
            Response.Write("<tr>")
            Response.Write("<td colspan='3' width='100%' align='center' valign='top' class='ModulerDashboard'>")
            Response.Write("<div class='LeftModulerDashboard'>")
            If Trim(CommonFxn.User.ModuleID) <> "" Then
                DisplayCenterSpreadModularFeatureList()
            Else
                LoadModularDashboard(False)
            End If
            Response.Write("</div>")

            'Response.Write("<div class='LeftModulerDashboard'>")
            'LoadPanel("CS51", "PO Statics", "ConfigRepCS(" & Chr(34) & "CS51" & Chr(34) & ")")
            'LoadContent51POStat("CS51")
            'Response.Write("</div>")

            Response.Write("<div class='RightModulerDashboard'>")

            Response.Write("<div class='RightModulerDBOption'>")
            LoadQuickLink()
            Response.Write("</div>")

            Response.Write("<div class='RightModulerDBOption'>")
            LoadFileCabinet()
            Response.Write("</div>")

            Response.Write("<div class='RightModulerDBOption'>")
            LoadAttention()
            Response.Write("</div>")

            Response.Write("<div class='RightModulerDBOption'>")
            LoadAlertsNExceptions()
            Response.Write("</div>")

            Response.Write("<div class='RightModulerDBOption'>")
            LoadPanel("CS61", "Configure Reports", "OpenFormParam(" & Chr(34) & "Reports/ReportConfigureNav.aspx?OptionID=301071000" & Chr(34) & ",1," & Chr(34) & " " & Chr(34) & "," & Chr(34) & "301071000" & Chr(34) & ")")
            LoadContent61ReportSubSystem("CS61")
            Response.Write("</div>")

            Response.Write("</div>")
            Response.Write("<div class='clear'>")
            Response.Write("<div style='display:none;'><img id='imgVerticalLimits' src='sysImages/blank.gif' width='1px' height='1px' alt='' /></div>")
            Response.Write("</div>")
            Response.Write("</td>")
            Response.Write("</tr>")
        End Sub

        Private Sub LoadModularDashboard(ByVal blnList As Boolean)
            Dim intLoop, intCount, iCss As Integer
            Dim blnPutLineBelow, blnExtendButton As Boolean
            Dim strURL, strImg As String

            strQry = " Select SysNav0.ModuleID, SysNav0.ModuleName as ModuleDs, Min(SysNav0.SeqNo) As ModuleSeq, " & _
                " /* SUM(dbo.GetCommunityAccessRight(sysNav2.OptionID)) As IsFeature, SysNav0.BGColor, SysNav0.ForeColor, */ " & _
                "        SysNav0.BGColor, SysNav0.ForeColor, SUM(dbo.GetUserAccessRight(sysNav2.OptionID, '" & CommonFxn.User.ID & "')) As IsRight,  " & _
                "                MAX(dbo.GetUserAccessRight(sysNav0.OptionID, '" & CommonFxn.User.ID & "')) As IsModuleRight,Isnull(SysNav0.ImgInfo,'') as ImgInfo,Isnull(SysNav0.Link,'') As Link, " & _
                " ISNULL (SysNav0.TooltipDescr,'') As Descr, SysNav0.ContainerNo, SysNav0.ContainerHeading " & _
                " From sysNav2 " & _
                " Inner Join SysNav1 on SysNav1.ModuleID = SysNav2.ModuleID And SysNav1.ObjID = SysNav2.ObjID " & _
                " Inner Join SysNav0 on SysNav0.ModuleID = SysNav1.ModuleID " & _
                " Inner Join UserRight ur On ur.OptionID = SysNav0.OptionID And ur.UserID = '" & CommonFxn.User.ID & "'" & _
                " Where SysNav0.recEnable = 1 And SysNav1.recEnable = 1 And SysNav2.recEnable = 1 And SysNav0.IsModule = 1 And ISNULL(sysNav2.URL,'') <> '' " & _
                " Group By sysNav0.ModuleID, ModuleName, SysNav0.BGColor, SysNav0.ForeColor, sysNav0.OptionID,SysNav0.TooltipDescr,sysNav0.ImgInfo,sysNav0.Link, " & _
                " SysNav0.ContainerNo, SysNav0.ContainerHeading " & _
                " Having SUM(dbo.GetCommunityAccessRight(sysNav2.OptionID)) > 0 and dbo.GetCommunityAccessRight(sysNav0.OptionID) > 0 " & _
                " Order by ContainerNo, ModuleSeq, sysNav0.ModuleID, ModuleName "
            ds = CommonFxn.GetData(strQry)

            Dim dtContainer As DataTable = ds.Tables(0).DefaultView.ToTable(True, "ContainerNo", "ContainerHeading")

            If IsNothing(ds) Then Exit Sub

            intCount = ds.Tables(0).Rows.Count Mod 3

            iCss = IIf(ds.Tables(0).Rows.Count > 12, 0, 1)
            Response.Write("<div style='padding:15px;'>")

            intLoop = 0
            Response.Write("<table border='0' cellspacing='0' width='100%'>")
            For CCount = 0 To dtContainer.Rows.Count - 1

                Response.Write("<tr><td align='left' class='ModuleHeader'>" & dtContainer.Rows(CCount)("ContainerHeading") & "</td></tr>")
                Response.Write("<tr><td class='ModuleContainer'>")
                Response.Write("<table cellpadding='5' cellspacing='5' border='0' width='100%'>")

                ' == Put Table Title ======================================================================================
                If blnList Then
                    strURL = "javascript:ShowModuleList(" & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", 1)"
                    Response.Write("<tr class='GroupHead' height='50'>")
                    Response.Write("<td nowrap colspan='4' width='100%' align='center' valign='middle' class='SmallCaps'>")
                    Response.Write("&nbsp;<a class='GroupHead SmallCaps' href='" & strURL & "'>Modules</a>&nbsp;</td>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If
                ' == Put Table Title ======================================================================================


                'DashBoard Anchor Start
                Response.Write("<tr><td><div id='Nav'>")
                blnExtendButton = False
                While intLoop < ds.Tables(0).Rows.Count
                    If dtContainer.Rows(CCount)("ContainerNo") <> ds.Tables(0).Rows(intLoop)("ContainerNo") Then
                        Exit While
                    End If

                    'ShowModuleListWithURL
                    If Trim(ds.Tables(0).Rows(intLoop).Item("Link")) <> "" Then
                        strURL = "javascript:ShowModuleListWithURL(" & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("Link")) & Chr(34) & ")"
                    Else
                        strURL = "javascript:ShowModuleList(" & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("ModuleID")) & Chr(34) & ", " _
                                      & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("ModuleDs")) & Chr(34) & ", 1)"
                    End If

                    If blnList Then

                        If intLoop = ds.Tables(0).Rows.Count - 1 Then
                            blnPutLineBelow = True
                        Else
                            blnPutLineBelow = False '' Trim(dt.Rows(intLoop + 1).Item("OptionID")) = ""
                        End If
                        Response.Write("<tr " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("ModuleID")) = Trim(CommonFxn.User.ModuleID), "class = 'silver'", "") & ">")
                        Response.Write("<td width='1%' align='center' valign='top' class='GroupBorderLeft " & IIf(blnPutLineBelow, " GroupBorderBottom", "") & "'>&nbsp;»&nbsp;</td>")
                        Response.Write("<td colspan='2' width='99%' align='left' valign='top' class='GroupBorderRight " & IIf(blnPutLineBelow, " GroupBorderBottom", "") & "'>")
                        Response.Write("<A class='AncHomePage' " & IIf(ds.Tables(0).Rows(intLoop).Item("CanModule") > 0, "href='" & strURL & "' ", " disabled = 'disabled' ") & " >")
                        Response.Write(Trim(ds.Tables(0).Rows(intLoop).Item("ModuleDs")) & "</a>")
                        Response.Write("</td>")
                        Response.Write("</tr>")

                    Else
                        strImg = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/" & Trim(ds.Tables(0).Rows(intLoop).Item("ImgInfo"))
                        Response.Write("<div>")
                        Response.Write("<div class='ModulerDashboardTD1' onclick='" & strURL & "' >")
                        Response.Write("<div class='ModulerDBTD1Img'>")
                        Response.Write("<img src='" & strImg & "' height='60px' width='60px'  />")
                        Response.Write("</div>")
                        Response.Write("<div class='ModulerDBTD1Txt'>")
                        Response.Write("<span onmouseover=javascript:descrip('OrderManagement_" & intLoop & "') onmouseout=javascript:descrip1('OrderManagement_" & intLoop & "') > ") 'For ToolTip by Anoop Rai'
                        Response.Write("<a  class='tooltip' " _
                               & " " & IIf(ds.Tables(0).Rows(intLoop).Item("IsRight") > 0 And ds.Tables(0).Rows(intLoop).Item("IsModuleRight") > 0, "", " disabled = 'disabled' ") & " " _
                               & " >" & Replace(Replace(Trim(ds.Tables(0).Rows(intLoop).Item("ModuleDs")), "\n", IIf(blnExtendButton, " ", Chr(13))), "_", " ") & _
                               " <span> " & _
                               " <img class='callout' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/callout.gif' /> " & _
                                Trim(ds.Tables(0).Rows(intLoop).Item("Descr")) & _
                               " </span>" & _
                                 " </a>")
                        ' " <strong>Most Light-weight Tooltip</strong><br /> " & _ title='" & Trim(ds.Tables(0).Rows(intLoop).Item("Descr")) & "'
                        Response.Write("</span>")
                        Response.Write("</div>")
                        Response.Write("<div class='clear'></div>")
                        Response.Write("</div>")
                        Response.Write("</div>")
                        intLoop += 1
                    End If

                End While
                'DashBoard Anchor End
                Response.Write("</div></td></tr>")
                Response.Write("</table>")

                Response.Write("</td></tr>")
            Next
            Response.Write("<tr><td style='border-top:1px solid #DDDDDD;'></td></tr>")
            Response.Write("</table>")
            Response.Write("</div>")
        End Sub
        Private Sub DisplayCenterSpreadModular()
            ' ===== Center Spread ==========================================
            Response.Write("<table width='100%' border='0' cellpadding='3' cellspacing='0'>")
            ' ----- Global Filter ------------------------------------------
            Response.Write("<tr>")
            'Response.Write("<td width='185px' valign='top' align='left'>")
            'LoadModularGlobalFilter()
            'Response.Write("</td>")
            ' --------------------------------------------------------------

            ' ----- Modules ------------------------------------------------
            Response.Write("<td width='100%' valign='top' align='center'><br/><br/>")
            LoadModularWorkFlow(False)
            Response.Write("<br/><br/><br/></td>")
            ' --------------------------------------------------------------
            Response.Write("<td width='1px' valign='top' align='left'>")
            Response.Write("<img id='imgVerticalLimits' src='sysImages/blank.gif' width='1px' height='380px' alt='' /></td>")
            Response.Write("</tr>")
            Response.Write("</table>")
            ' ==============================================================

        End Sub
        Private Sub LoadModularGlobalFilter()
            ' ----- Load Global Filter -------------------------------------
            strQry = " Select ContentID, ContentDs, AddOnValue " & _
                " From sysFormConfig Where FormID = 'GLOBALSELECTION' And ShowNoShow > 0 " & _
                " Order by SeqNo "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Exit Sub
            ' --------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' == Put Table Title ======================================================================================
            Response.Write("<tr class='GroupHead' height='20'>")

            Response.Write("<td nowrap colspan='3' width='99%' align='center' valign='middle' class='SmallCaps'>")
            Response.Write("&nbsp;Selection&nbsp;</td>")

            ' Configure
            Response.Write("<td nowrap nowrap width='1%' align='left' valign='middle' class='BorderLeftWhite'>")
            Response.Write("<img style='cursor: pointer; margin-top: 2px; margin-bottom: 2px; margin-left: 2px; margin-right: 2px;' " _
                    & " onclick='alert(" & Chr(34) & "Configure" & Chr(34) & ")' alt='Configure' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox_white.gif' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' =========================================================================================================

            ' == Put Selection Row ====================================================================================
            Dim intLoop As Integer
            Dim strContentID, strSelectedValue, strLRadioOnSelect As String
            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                strContentID = ds.Tables(0).Rows(intLoop).Item("ContentID")
                strSelectedValue = ""

                Response.Write("<tr>")
                Response.Write("<td nowrap colspan='4' width='100%' align='Left' valign='middle' " _
                    & " class='questions Bold GroupBorderLeft GroupBorderRight " & IIf(intLoop > 0, "BorderTop", "") & "' >")
                Response.Write("<input type='hidden' id=hdGFContentID' name=hdGFContentID' value='" & strContentID & "' />")
                Response.Write("&nbsp;" & ds.Tables(0).Rows(intLoop).Item("ContentDs") & "&nbsp;</td>")
                Response.Write("</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td width='1%' class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td nowrap width='49%' align='Left' valign='middle'>")
                Response.Write("<input type='radio' name='rdGFRadio" & strContentID & "' id='rdGFRadio" & strContentID & "' " _
                   & " " & IIf(Trim(strSelectedValue) = "", " checked ", "") & " " _
                   & " value='0' onclick='" & strLRadioOnSelect & "' />")
                Response.Write("&nbsp;<a class='questext' href='javascript:" & strLRadioOnSelect & "'>All</a>")
                Response.Write("&nbsp;</td>")

                strLRadioOnSelect = "" ' "SetRadioValue(GetValueObj('hdObjRd')" & strSpecialFieldPrefix & "[##], " _
                ' & " GetValueObj('hdObjVal')" & Trim(drRow.Item("ContentID")) & ", " & rowNumber & ")"

                Response.Write("<td nowrap width='49%' align='Left' valign='middle'>")
                Response.Write("<input type='radio' name='rdGFRadio" & strContentID & "' id='rdGFRadio" & strContentID & "' " _
                   & " " & IIf(Trim(strSelectedValue) <> "", " checked ", "") & " " _
                   & " value='0' onclick='" & strLRadioOnSelect & "' />")
                Response.Write("&nbsp;<a class='questext' href='javascript:" & strLRadioOnSelect & "'>Selected</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("</td>")
                Response.Write("<td width='1%' class='GroupBorderRight'>&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td width='1%' class='GroupBorderLeft'>&nbsp;</td>")
                Response.Write("<td nowrap colspan='2' width='98%' align='Left' valign='middle'>")
                Response.Write("")
                Response.Write("&nbsp;</td>")
                Response.Write("</td>")
                Response.Write("<td width='1%' class='GroupBorderRight'>&nbsp;</td>")
                Response.Write("</tr>")

            Next
            ' =========================================================================================================

            Response.Write("<tr><td colspan='4' class='FourPX GroupBorderTop'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
        Private Sub LoadModularWorkFlow(ByVal blnList As Boolean)
            Dim intLoop, intCount, iWidth, iHeight As Integer
            Dim blnPutLineBelow, blnExtendButton As Boolean
            Dim strURL As String

            ds = FrontObject.GetModularData()

            intCount = ds.Tables(0).Rows.Count Mod 3

            Response.Write("<table cellspacing='0' cellpadding='2' width='" & IIf(blnList, "100%", "10%") & "' border='0'>")
            ' == Put Table Title ======================================================================================
            If blnList Then
                strURL = "javascript:ShowModuleList(" & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", 1)"
                Response.Write("<tr class='GroupHead' height='50'>")
                Response.Write("<td nowrap colspan='3' width='100%' align='center' valign='middle' class='SmallCaps'>")
                Response.Write("&nbsp;<a class='GroupHead SmallCaps' href='" & strURL & "'>Modules</a>&nbsp;</td>")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' =========================================================================================================

            ' == Put Buttons ==========================================================================================
            intLoop = 0 : blnExtendButton = False
            While intLoop < ds.Tables(0).Rows.Count
                strURL = "javascript:ShowModuleList(" & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("ModuleID")) & Chr(34) & ", " _
                    & Chr(34) & Trim(ds.Tables(0).Rows(intLoop).Item("ModuleDs")) & Chr(34) & ", 1)"
                If blnList Then
                    If intLoop = ds.Tables(0).Rows.Count - 1 Then
                        blnPutLineBelow = True
                    Else
                        blnPutLineBelow = False '' Trim(dt.Rows(intLoop + 1).Item("OptionID")) = ""
                    End If
                    Response.Write("<tr " & IIf(Trim(ds.Tables(0).Rows(intLoop).Item("ModuleID")) = Trim(CommonFxn.User.ModuleID), "class = 'silver'", "") & ">")
                    Response.Write("<td width='1%' align='center' valign='top' class='GroupBorderLeft " & IIf(blnPutLineBelow, " GroupBorderBottom", "") & "'>&nbsp;»&nbsp;</td>")
                    Response.Write("<td colspan='2' width='99%' align='left' valign='top' class='GroupBorderRight " & IIf(blnPutLineBelow, " GroupBorderBottom", "") & "'>")
                    Response.Write("<A class='AncHomePage' " & IIf(ds.Tables(0).Rows(intLoop).Item("CanModule") > 0, "href='" & strURL & "' ", " disabled = 'disabled' ") & " >")
                    Response.Write(Trim(ds.Tables(0).Rows(intLoop).Item("ModuleDs")) & "</a>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                Else
                    If intLoop Mod 3 = 0 Then Response.Write("</tr><tr>")

                    iWidth = 180 : iHeight = IIf(ds.Tables(0).Rows.Count > 12, "70", "80")
                    If intCount > 0 And intLoop = ds.Tables(0).Rows.Count - 1 Then
                        blnExtendButton = True
                        If intCount = 1 Then iHeight = 30
                        iWidth += (3 - intCount) * 183
                    End If

                    Response.Write("<td width=1%' valign='top' align='Left' " & IIf(blnExtendButton, "Colspan='" & (4 - intCount) & "'", "") & ">")
                    Response.Write("<input type='button' id='btn' name='btn' " _
                        & " " & IIf(ds.Tables(0).Rows(intLoop).Item("IsRight") > 0 And ds.Tables(0).Rows(intLoop).Item("IsModuleRight") > 0, "", " disabled = 'disabled' ") & " " _
                        & " onclick='" & strURL & "'  " _
                        & " style='font-size:12px;width:" & iWidth & "px;height:" & iHeight & "px; background:" & Trim(ds.Tables(0).Rows(intLoop).Item("BGColor")) & "; color:" & Trim(ds.Tables(0).Rows(intLoop).Item("ForeColor")) & "' class='Dashboard' " _
                        & " value= '" & Replace(Replace(Trim(ds.Tables(0).Rows(intLoop).Item("ModuleDs")), "\n", IIf(blnExtendButton, " ", Chr(13))), "_", " ") & "' />")
                    Response.Write("</td>")
                    Response.Write("")
                End If
                intLoop += 1
            End While
            ' =========================================================================================================

            Response.Write("</table>")
        End Sub
        'Private Function LoadDataTables() As Boolean
        '    Dim strQry As String
        '    Dim drow As DataRow

        '    ' -- Load Team Header --------------------------
        '    strQry = " Select ISNULL(Sys.ModuleID,'') as ModuleID, " & _
        '        " ISNULL(Sys.Module_Name,'') as ModuleName, ISNULL(Sys.OptionName,'') as OptionName, ISNULL(sys.OptionID,'') as OptionID, " & _
        '        " ISNULL(Sys.Module_Type,'') as ModuleType, ISNULL(Sys.URL,'') as URL " & _
        '        " From SysModuleOption Sys " & _
        '        " Order By ModuleType, ModuleID "
        '    strQry &= "             " & Chr(253) & "            " & _
        '           " Select ISNULL(Sys.ModuleID,'') as ModuleID, " & _
        '           " ISNULL(Sys.Module_Name,'') as ModuleName, ISNULL(Sys.OptionName,'') as OptionName, ISNULL(sys.OptionID,'') as OptionID, " & _
        '           " ISNULL(Sys.Module_Type,'') as ModuleType, ISNULL(Sys.URL,'') as URL" & _
        '           " From SysModuleOption Sys Where Module_Type in('01','02','03') "


        '    ds = CommonFxn.GetData(strQry)
        '    dtHdr = ds.Tables(0)
        '    dtItem = ds.Tables(1)
        '    Return True
        'End Function
        'Private Sub DisplayCenterSpreadV2()
        '    ' -----------------------Main Table-----------------------------
        '    Dim intLoop As Integer

        '    Response.Write("<table width='100%' border='0' cellpadding='3' cellspacing='0' >")
        '    Response.Write("<tr>")
        '    Response.Write("<td valign='top' align='left'>")
        '    Response.Write("&nbsp;<a class='AncHomePage' href='javascript:stkaeholdersMenu(1)'>STAKE HOLDERS</a>")
        '    'Response.Write("<input id='btnStakeHolders' class='InputButtonBorder XSmall' style='width:180px;height: 40px' onclick='stkaeholdersMenu(1)' type='button' value='Stake Holders' name='btnStakeHolders'>&nbsp;")
        '    Response.Write("</td>")
        '    Response.Write("<td valign='top' align='middle'>")
        '    Response.Write("&nbsp;<a class='AncHomePage' href='javascript:ModuleMenu(1)'>MODULE WISE</a>")
        '    'Response.Write("<input id='btnModule' class='InputButtonBorder XSmall' style='width:180px;height: 40px' onclick='ModuleMenu(1)' type='button' value='Module Wise' name='btnModule'>&nbsp;")
        '    Response.Write("</td>")
        '    Response.Write("<td valign='top' align='left'>")
        '    Response.Write("&nbsp;<a class='AncHomePage' href='javascript:UserMenu(1)'>USER WISE</a>")
        '    'Response.Write("<input id='btnuser' class='InputButtonBorder XSmall' style='width:180px;height: 40px' onclick='UserMenu(1)' type='button' value='User Wise' name='btnuser'>&nbsp;")
        '    Response.Write("</td>")
        '    ' -----------------------STAKE HOLDERS---------------------------
        '    Response.Write("<tr>")
        '    Response.Write("<td width='155px' valign='top' align='left'>")
        '    Response.Write("<table style='visibility:hidden' id='tblstakeholder' width='25%' border='1' cellpadding='3' cellspacing='0'>")
        '    intLoop = 0
        '    While intLoop < dtHdr.Rows.Count
        '        If Trim(dtHdr.Rows(intLoop).Item("ModuleType")) = "02" Then
        '            Response.Write("<tr>")
        '            Response.Write("<td width='255px' valign='top' align='Left'>")
        '            Response.Write("<input id = 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' class = 'InputButtonBorder XSmall SmallCaps' onclick='javascript:javascript:Showlist(" & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("OptionID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("ModuleID")) & Chr(34) & ")' style = 'width:180px;height: 60px' type='button' value= '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "'  name= 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' >&nbsp;")
        '            Response.Write("</td>")
        '            Response.Write("</tr>")
        '        End If
        '        intLoop += 1
        '    End While
        '    Response.Write("</table>")
        '    Response.Write("</td>")
        '    ' -------------------------------------------------------------
        '    ' -----------------------MODULE WISE---------------------------
        '    Response.Write("<td width='285px' valign='top' align='left'>")
        '    Response.Write("<table style='visibility:hidden' id='tblModuleWise' width='25%' border='1' cellpadding='3' cellspacing='0'>")
        '    Response.Write("<tr>")
        '    intLoop = 0
        '    While intLoop < dtHdr.Rows.Count
        '        If Trim(dtHdr.Rows(intLoop).Item("ModuleType")) = "01" Then
        '            If intLoop < 4 Then
        '                Response.Write("<td width='155px' valign='top' align='Left'>")
        '                Response.Write("<input id = 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' class = 'InputButtonBorder XSmall SmallCaps' onclick='javascript:javascript:Showlist(" & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("OptionID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("ModuleID")) & Chr(34) & ")' style = 'width:180px;height: 60px' type='button' value= '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "'  name= 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' >&nbsp;")
        '                Response.Write("</td>")
        '            Else
        '                If intLoop = 4 Then
        '                    Response.Write("</tr>")
        '                    Response.Write("<tr>")
        '                End If
        '                Response.Write("<td width='155px' valign='top' align='Left'>")
        '                Response.Write("<input id = 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' class = 'InputButtonBorder XSmall SmallCaps' onclick='javascript:javascript:Showlist(" & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("OptionID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("ModuleID")) & Chr(34) & ")' style = 'width:180px;height: 60px' type='button' value= '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "'  name= 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' >&nbsp;")
        '                Response.Write("</td>")
        '            End If
        '        End If
        '        intLoop += 1
        '    End While
        '    Response.Write("</tr>")
        '    Response.Write("</table>")
        '    ' -----------------------------------------------------------
        '    ' -----------------------USER WISE---------------------------
        '    Response.Write("<td width='155px' valign='top' align='left'>")
        '    Response.Write("<table style='visibility:hidden' id='tblUserWise' width='25%' border='1' cellpadding='3' cellspacing='0'>")
        '    intLoop = 0
        '    While intLoop < dtHdr.Rows.Count
        '        If Trim(dtHdr.Rows(intLoop).Item("ModuleType")) = "03" Then
        '            Response.Write("<tr>")
        '            Response.Write("<td width='255px' valign='top' align='Left'>")
        '            Response.Write("<input id = 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' class = 'InputButtonBorder XSmall SmallCaps' onclick='javascript:javascript:Showlist(" & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("OptionID")) & Chr(34) & "," & Chr(34) & Trim(dtHdr.Rows(intLoop).Item("ModuleID")) & Chr(34) & ")' style = 'width:180px;height: 60px' type='button' value= '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "'  name= 'btn' & '" & Trim(dtHdr.Rows(intLoop).Item("ModuleName")) & "' >&nbsp;")
        '            Response.Write("</td>")
        '            Response.Write("</tr>")
        '        End If
        '        intLoop += 1
        '    End While
        '    Response.Write("</tr>")
        '    Response.Write("</table>")

        '    Response.Write("</tr>")

        '    Response.Write("<input type='hidden' name='hdstakeholderhide'value ='0'/>")
        '    Response.Write("<input type='hidden' name='hdModuleHide'value ='0'/>")
        '    Response.Write("<input type='hidden' name='hdUserHide'value ='0'/>")

        '    Response.Write("<tr>")
        '    Response.Write("<td width='155px' valign='top' align='left'>")

        '    Response.Write("<table style='visibility:hidden' id='tblTransaction' width='25%' border='1' cellpadding='3' cellspacing='0'>")
        '    Response.Write("<tr>")
        '    intLoop = 0
        '    For intLoop = 0 To dtItem.Rows.Count - 1
        '        Response.Write("<td valign='top' align='left'>")
        '        Response.Write("<input id = 'btnTransaction' & '" & Trim(dtItem.Rows(intLoop).Item("ModuleName")) & "' class = 'InputButtonBorder XXSmall' onclick='javascript:javascript:OpenForm(" & Trim(dtItem.Rows(intLoop).Item("OptionID")) & ")' style = 'width:90px;height: 60px' type='button' value='" & Trim(dtItem.Rows(intLoop).Item("OptionName")) & "' name='btnTransaction' & '" & Trim(dtItem.Rows(intLoop).Item("ModuleName")) & "'>&nbsp;")
        '        Response.Write("</td>")
        '        Response.Write("<td valign='top' align='left'>")
        '        Response.Write("<input id = 'btnTransaction' & '" & Trim(dtItem.Rows(intLoop).Item("ModuleName")) & "' class='InputButtonBorder XXSmall' onclick='javascript:javascript:OpenForm(" & Trim(dtItem.Rows(intLoop).Item("OptionID")) & ")' style='width:90px;height: 60px' type='button' value='Reports' name= '" & Trim(dtItem.Rows(intLoop).Item("OptionName")) & "' & '" & Trim(dtItem.Rows(intLoop).Item("ModuleName")) & "'>&nbsp;")
        '        Response.Write("</td>")
        '        Response.Write("</tr>")
        '    Next
        '    Response.Write("</table>")
        '    Response.Write("</td>")
        '    Response.Write("</tr>")

        '    Response.Write("</table>")
        'End Sub
#Region " Modular FeatureList "
        Private Sub DisplayCenterSpreadModularFeatureList()
            Dim strURL As String

            Response.Write("<table width='100%' border='0' cellpadding='1' cellspacing='0'>")
            ' ===== Display Title Row ======================================
            Response.Write("<tr>")
            ' ----- Left Panel - Module List -------------------------------
            'Response.Write("<td rowspan='2' width='15%' valign='top' align='left' class='GroupBorderRight'>")
            'LoadModularWorkFlow(True)
            'Response.Write("</td>")
            ' --------------------------------------------------------------
            strURL = "javascript:ShowModuleList(" & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ", 1)"
            Response.Write("<td colspan='2' width='80%' valign='middle' align='center' class='GroupHead SmallCaps' style='Font-Size: 14px'><big>" & Replace(Replace(CommonFxn.User.ModuleDs, "_", " "), "\n", " ") & " Module</big></td>")
            Response.Write("<td width='5%' valign='top' align='right' class='GroupHead'>")
            Response.Write("<input type='button' id='btnExit' name='btnExit' value='Home' class='InputTopButton' style='' onclick='" & strURL & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ==============================================================

            ' ----- Feature Heading ----------------------------------------
            strQry = " Select Distinct f.FeatureType, f.FeatureGroupID, f.FeatureGroupDs, f.FeatureID, f.FeatureDs, f.FeatureeSeq, f.OptionID, f.URL, f.recEnable, f.recDt " & _
                " From sysModuleFeature f " & _
                " Inner Join UserRight u on u.OptionID = f.OptionID And u.UserID = '" & CommonFxn.User.ID & "' " & _
                " Inner Join sysModule m on m.ModuleID = f.ModuleID " & _
                " Where f.ModuleID = '" & Trim(CommonFxn.User.ModuleID) & "' And f.recEnable=1 " & _
                " Order By FeatureGroupID, FeatureGroupDs, FeatureeSeq, FeatureID, FeatureDs "
            ds = CommonFxn.GetData(strQry)
            ' --------------------------------------------------------------

            ' ===== Display Feature List ===================================
            Response.Write("<tr>")
            Response.Write("<td width='40%' valign='top' align='center' class='GroupBorderLeft GroupBorderRight'>")
            DisplayModularFeatureList(ds.Tables(0), "FeatureType < 5")
            Response.Write("</td>")
            Response.Write("<td width='40%' valign='top' align='center' class='GroupBorderLeft'>")
            DisplayModularFeatureList(ds.Tables(0), "FeatureType >= 5")
            Response.Write("</td>")
            Response.Write("<td width='5%' valign='top' align='left'>")
            Response.Write("<img id='imgVerticalLimits' src='sysImages/blank.gif' width='1px' height='280px' alt='' /></td>")
            Response.Write("</tr>")
            ' ==============================================================
            Response.Write("</table>")

        End Sub
        Private Sub DisplayModularFeatureList(ByVal dt As DataTable, ByVal strFilter As String)

            Dim dr() As DataRow

            dr = dt.Select(strFilter, "OptionID,FeatureGroupID, FeatureType, FeatureGroupDs, FeatureeSeq, FeatureDs ")
            '' strQry = " Select f.FeatureType, f.FeatureGroupID, f.FeatureGroupDs, f.FeatureID, f.FeatureDs, f.FeatureeSeq, f.OptionID, f.URL, f.recEnable, f.recDt " & _

            Response.Write("<table width='100%' border='0' cellpadding='3' cellspacing='0'>")

            ' ----- Feature List -------------------------------------------
            Dim intLoop As Integer
            Dim strFeatureGroupID, strURL As String
            intLoop = 0
            While intLoop < dr.Length
                strFeatureGroupID = Trim(dr(intLoop).Item("FeatureGroupID"))
                If Trim(dr(intLoop).Item("FeatureGroupDs")) <> "" Then
                    Response.Write("<tr class='silver'><td colspan='100' align='left' valign='top' class='questions Bold'>")
                    Response.Write("" & Trim(dr(intLoop).Item("FeatureGroupDs")) & "</td></tr>")
                End If

                Do While intLoop < dr.Length
                    If Trim(dr(intLoop).Item("FeatureGroupID")) <> strFeatureGroupID Then Exit Do
                    strURL = "javascript:OpenFormParam(" & Chr(34) & Trim(dr(intLoop).Item("URL")) & Chr(34) & ", " _
                        & " 0, " & Chr(34) & Replace(strUserParam, "'", "&#39;") & Chr(34) & ", " _
                        & " " & Chr(34) & Trim(dr(intLoop).Item("OptionID")) & Chr(34) & ")"

                    Response.Write("<tr>")
                    Response.Write("<td width='1%' align='center' valign='top' class=''>&nbsp;»&nbsp;</td>")
                    Response.Write("<td colspan='2' width='99%' align='left' valign='top' class=''>")
                    If Trim(dr(intLoop).Item("URL")) <> "" Then
                        Response.Write("<A class='AncHomePage' href='" & strURL & "'>" & Trim(dr(intLoop).Item("FeatureDs")) & "</a>")
                    Else
                        Response.Write("<A>" & Trim(dr(intLoop).Item("FeatureDs")) & "</a>")
                    End If

                    Response.Write("</td>")
                    Response.Write("</tr>")
                    intLoop += 1
                Loop
            End While
            ' --------------------------------------------------------------

            Response.Write("</table>")

        End Sub
#End Region
#End Region

#Region " Get Time Zone Details "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveTimeZones(ByVal intTimeZone As Int16, ByVal strTimeZoneID As String) As Int16
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            Return FrontObject.SaveTimeZones(intTimeZone, strTimeZoneID)
        End Function
#End Region

#Region " Dashboard "
        Public Sub LoadQuickLink()
            LoadPanel("QuickLink", "Quick Link", "SetShortcuts()")
        End Sub
        Public Sub LoadFileCabinet()
            Dim strAncConfigure As String = ""
            If CommonFxn.User.LoggedIn And CommonFxn.User.ContactType < 1 Then strAncConfigure = "EditGenDef(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & Chr(34) & "," & Chr(34) & "245" & Chr(34) & "," & Chr(34) & "05" & Chr(34) & ")"
            LoadPanel("FileCabinet", "File Cabinet", strAncConfigure)
        End Sub
        Public Sub LoadAlertsNExceptions()
            Dim strAncConfigure As String = ""
            If CommonFxn.User.LoggedIn And CommonFxn.User.ContactType < 1 Then strAncConfigure = "OpenFormParam(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/SysAlert/SysAlertConfig.aspx?OptionID=301086000&MainID=05" & Chr(34) & ",0)"
            LoadPanel("AlertNException", "Alerts", strAncConfigure)
        End Sub
        Public Sub LoadCenterSpread()
            Dim drCS() As DataRow
            Dim intLoop As Integer
            Dim strID, strConfigString As String
            Dim intExShowNoShow As FrontCommon.FormContentShow


            drCS = dtFormConfig.Select("Substring(ContentID,1,2) = 'CS' And IsApplicable > 0", "SeqNo,ContentID")

            For intLoop = 0 To drCS.Length - 1
                strID = Trim(drCS(intLoop).Item("ContentID"))
                strConfigString = Trim(drCS(intLoop).Item("ConfigString"))
                intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, strID)

                ' -- Put Table Title ----------------------------------------
                Response.Write("<table name='exHdr" & strID & "' id='exHdr" & strID & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                    & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

                Response.Write("<tr class='silver' height='20'>")
                ' Collapse / Expand
                Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderTopSilver'>")
                Response.Write("<img style='cursor: pointer; margin-left: 4px; margin-right: 2px;' " & _
                        " onclick='ShowCSTree(" & Chr(34) & strID & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " title='" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "Collapse", "Expand") & "' " & _
                        " name='exImg" & strID & "' id='exImg" & strID & "' />")
                Response.Write("</td>")

                ' Title
                Response.Write("<td nowrap width='" & IIf(Trim(strConfigString) = "", 96, 95) & "%' " _
                    & " colspan='" & IIf(Trim(strConfigString) = "", 2, 1) & "' " _
                    & " align='left' valign='middle' class='BorderTopSilver'>")
                Response.Write("&nbsp;<a class='AncHomePage' href='javascript:ShowCSTree(" & Chr(34) & "" & strID & "" & Chr(34) & ")'>")
                Response.Write(Trim(drCS(intLoop).Item("ContentDs")))
                Response.Write("</a>&nbsp;</td>")

                ' Refresh - via Image
                Response.Write("<td nowrap id='ex" & strID & "' name='ex" & strID & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                    & " nowrap width='1%' align='left' valign='middle' class='BorderLeftWhite BorderTopSilver'>")
                Response.Write("<img style='cursor: pointer; margin-top: 1px; margin-bottom: 2px; margin-left: 2px; margin-right: 2px;' " & _
                        " onclick='LoadCS(" & Chr(34) & strID & Chr(34) & ",0)' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/refresh.gif' " & _
                        " title='Refresh' />")
                Response.Write("<input type='hidden' name='hdLoaded" & strID & "' id='hdLoaded" & strID & "' value='0' />")
                Response.Write("</td>")

                ' Configure - via Image
                If Trim(strConfigString) <> "" Then
                    Response.Write("<td nowrap id='ex" & strID & "' name='ex" & strID & "' " _
                        & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                        & " width='1%' align='left' valign='middle' class='BorderLeftWhite BorderTopSilver Bold' title='Configure'>")
                    Response.Write("<img style='cursor: pointer; margin-top: 1px; margin-bottom: 2px; margin-left: 2px; margin-right: 2px;' " _
                        & " onclick='" & Replace(strConfigString, "'", Chr(34)) & "' " _
                        & " alt='Configure' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' />")
                    Response.Write("</td>")
                End If

                ' Minimize / Maximize
                Response.Write("<td width='1%' onclick='javascript:ShowCSTree(" & Chr(34) & "" & strID & "" & Chr(34) & ")' " _
                    & " nowrap align='center' valign='top' style='cursor: pointer' class='BorderLeftWhite BorderTopSilver Bold'>")
                Response.Write("<span class='NinePX'>&nbsp;</span>")
                If intExShowNoShow = FrontCommon.FormContentShow.Expand Then
                    Response.Write("<span title='Minimize' id='exMM" & strID & "' style='Font-Family: Arial;font-size:15pt;font-weight:bold'>_</span>")
                Else
                    Response.Write("<span title='Maximize' id='exMM" & strID & "' style='Font-Family: Arial;font-size:15pt;font-weight:bold'>&#9633;</span>")
                End If
                Response.Write("<span class='NinePX'>&nbsp;</span></td>")

                ' Close
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "" & strID & "" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                    " title='Hide' class='BorderLeftWhite BorderRightSilver BorderTopSilver Bold'>&nbsp;x&nbsp;</td>")
                Response.Write("</tr>")
                ' ----------------------------------------------------------

                Response.Write("<tr id='ex" & strID & "' name='ex" & strID & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td id='exInfo" & strID & "' name='exInfo" & strID & "'" _
                    & " colspan='6' align='center' valign='top' class='BorderLeftSilver BorderRightSilver questext2'>")
                ' -- Details ------------------------------------------------
                Response.Write("-- Not Loaded yet --")
                ' ----------------------------------------------------------
                Response.Write("</td></tr>")

                ' -- Gap ---------------------------------------------------
                Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
                Response.Write("</table>")
                ' ----------------------------------------------------------
            Next
            ' ----------------------------------------------------------
        End Sub
        Public Sub LoadPanel(ByVal PanelID As String, ByVal CaptionName As String, ByVal ConfigureFX As String, Optional ByVal Refreshable As Boolean = True, Optional ByVal Closeable As Boolean = True)
            Dim intHideCol As Int16
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, PanelID)
            intHideCol = 0 + IIf(Trim(ConfigureFX) <> "", 0, 1) + IIf(Refreshable, 0, 1) + IIf(Closeable, 0, 1)
            ' == Put Table Title ======================================================================================
            Response.Write("<table name='exHdr" & PanelID & "' id='exHdr" & PanelID & "' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")

            Response.Write("<tr class='GroupHead' height='20'>")

            ' Collapse / Expand
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class=''>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowCSTree(" & Chr(34) & PanelID & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " title='" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "Collapse", "Expand") & "' " & _
                    " name='exImg" & PanelID & "' id='exImg" & PanelID & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap width='" & (95 + intHideCol) & "%' colspan='" & (1 + intHideCol) & "' " _
                & " align='left' valign='middle' class='questions'>")
            Response.Write("<input type='hidden' name='hdLoaded" & PanelID & "' id='hdLoaded" & PanelID & "' value='0' />")
            Response.Write("&nbsp;<a class='AncHomePage' style='color: white' href='javascript:ShowCSTree(" & Chr(34) & PanelID & Chr(34) & ")'>")
            Response.Write(CaptionName & "</a>&nbsp;</td>")

            ' Refresh - via Image
            If Refreshable Then
                Response.Write("<td nowrap id='ex" & PanelID & "' name='ex" & PanelID & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                    & " nowrap width='1%' align='left' valign='middle' class='BorderLeftWhite'>")
                Response.Write("<img style='cursor: pointer; margin-top: 1px; margin-bottom: 2px; margin-left: 2px; margin-right: 2px;' " & _
                        " onclick='LoadCS(" & Chr(34) & "" & PanelID & "" & Chr(34) & ",1)' " & _
                        " alt='Refresh' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/refresh.gif' />")
                Response.Write("</td>")
            End If

            ' Configure - via Image
            If Trim(ConfigureFX) <> "" Then
                Response.Write("<td nowrap id='ex" & PanelID & "' name='ex" & PanelID & "' " _
                                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                                & " nowrap width='1%' align='left' valign='middle' class='BorderLeftWhite'>")
                Response.Write("<img style='cursor: pointer; margin-top: 2px; margin-bottom: 2px; margin-left: 2px; margin-right: 2px;' " _
                        & " onclick='" & ConfigureFX & "' " _
                        & " alt='Configure' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox_white.gif' />")
                Response.Write("</td>")
            End If

            ' Minimize / Maximize
            Response.Write("<td width='1%' onclick='javascript:ShowCSTree(" & Chr(34) & "" & PanelID & "" & Chr(34) & ")' " & _
                " nowrap align='center' valign='top' style='cursor: pointer' class='BorderLeftWhite'>")
            Response.Write("<span class='NinePX'>&nbsp;</span>")
            If intExShowNoShow = FrontCommon.FormContentShow.Expand Then
                Response.Write("<span title='Minimize' id='exMM" & PanelID & "' style='cursor: pointer; Font-Family: Arialfont-size:15pt;font-weight:bold'>_</span>")
            Else
                Response.Write("<span title='Maximize' id='exMM" & PanelID & "'style='cursor: pointer; Font-Family: Arial;font-size:15pt;font-weight:bold'>&#9633;</span>")
            End If
            Response.Write("<span class='NinePX'>&nbsp;</span></td>")

            ' Hide
            If Closeable Then
                Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "" & PanelID & "" & Chr(34) & ")' " & _
                    " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                    " title='Hide' class='BorderLeftWhite'>&nbsp;x&nbsp;</td>")
            End If
            Response.Write("</tr>")
            ' =========================================================================================================

            ' --- Put Legends --------------------------------------------
            If PanelID = "AlertNException" Then
                Response.Write("<tr id='ex" & PanelID & "' name='ex" & PanelID & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>" & vbNewLine)
                Response.Write("<td nowrap class='GroupBorderLeft GroupBorderRight' colspan='6' align=center valign=top>")
                Response.Write("	    <span style='width:'40px height: 20px' class='bg2 BorderBlackLeft BorderBlackRight BorderBlackTop BorderBlackBottom NinePX'>&nbsp;&nbsp;</span>")
                Response.Write("	    <span class='NinePX'>Exceptions&nbsp;&nbsp;</span>")
                Response.Write("	    <span style='width:'40px height: 40px' class='bg1 BorderBlackLeft BorderBlackRight BorderBlackTop BorderBlackBottom NinePX'>&nbsp;&nbsp;</span>")
                Response.Write("	    <span class='NinePX'>Recently Done</span>")
                Response.Write("</td></tr>")
                Response.Write("<tr id='ex" & PanelID & "' name='ex" & PanelID & "' " _
                    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
                Response.Write("<td colspan='6' class='GroupBorderLeft GroupBorderRight FourPX'>&nbsp;</td></tr>")
            End If
            ' ------------------------------------------------------------

            ' -- Details ------------------------------------------------
            Response.Write("<tr id='ex" & PanelID & "' name='ex" & PanelID & "' " _
                & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>" & vbNewLine) '02dc'

            Response.Write("<td id='exInfo" & PanelID & "' name='exInfo" & PanelID & "' " _
                & " colspan='6' align='center' style='cursor:pointer' class='GroupBorderLeft GroupBorderRight '>")
            Response.Write("-- Not Loaded yet --")
            Response.Write("</td></tr>")
            ' ----------------------------------------------------------

            ' -- Gap ---------------------------------------------------
            Response.Write("<tr><td colspan='6' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            ' ----------------------------------------------------------
        End Sub

#Region " Center Spread - Contents "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadPanelContentViaAJAX(ByVal str0FormID As String, ByVal str0ContentID As String, ByVal int0ForceReload As Int16) As String

            ' --- Initialize Class Variables -----------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strFormID = str0FormID
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            ' ------------------------------------------------------------

            ' --- Load Contetns ------------------------------------------
            Dim strHTML As String
            strHTML = ""
            Select Case Trim(str0ContentID)
                Case "CS01"             ' Sample Request - Quick Search
                    strHTML = FrontObject.BuildSelectionCriteriaContent(strFormID, 0, str0ContentID, "301006001", "Sampling/SmplAddEntry.aspx?OptionID=301006000&Mode=1&pRowID=&ItemID=")

                Case "CS02"             ' PO - Quick Search
                    strHTML = FrontObject.BuildSelectionCriteriaContent(strFormID, 0, str0ContentID, "301015001", "PO/POAddSelectPOType.aspx?OptionID=301015000&POTypes=900011")
                Case "CS03"             ' Vendor PO - Quick Search
                    strHTML = FrontObject.BuildSelectionCriteriaContent(strFormID, 0, str0ContentID, "302015001", "PO/POAddSelectPOType.aspx?OptionID=302015000&POTypes=900012")
                Case "CS04"             ' Shipping Invoice - Quick Search
                    strHTML = FrontObject.BuildSelectionCriteriaContent(strFormID, 0, str0ContentID, "301031000", "Shipping/InvoiceAddEntry.aspx?OptionID=301031000")

                Case "CS51"             ' Purchase Order Statistics
                    strHTML = LoadContent51POStat(str0ContentID)
                Case "CS52"             ' Pending PO to ship
                    strHTML = LoadContent51PO2Ship(str0ContentID)
                Case "CS56"             ' Purchase Order Modification log
                    strHTML = LoadContent56POModLog(str0ContentID)
                Case "CS71"             ' Comment Log
                    strHTML = LoadContent71CommentLog(str0ContentID)
                Case "CS61"             ' Report Sub-system
                    strHTML = LoadContent61ReportSubSystem(str0ContentID)
                Case "CS62"             ' Fund Flow Operational
                    strHTML = LoadContent62FundFlowOperational(str0ContentID)
                Case "QuickLink"        ' Quick Links
                    strHTML = LoadContentQuickLink(str0ContentID)
                Case "FileCabinet"      ' File Cabinet
                    strHTML = LoadContentFileCabinet(str0ContentID)
                Case "Attention"        ' Attention
                    strHTML = LoadContentAttentionCount(str0ContentID, int0ForceReload)
                Case "AlertNException"  ' Alerts 'n' Exceptions
                    strHTML = LoadContentAlertNException(str0ContentID)
                Case "CS91"             ' Commission Statistics
                    strHTML = LoadContent91Commission(str0ContentID)
                Case "CS92"             ' Commercial Invoice Statistics
                    strHTML = LoadContent92Invoice(str0ContentID)
                Case "CS81"             ' PO Periodic Comparison
                    strHTML = LoadContent81PO(str0ContentID)
                Case "CS93"             ' Commission Periodic Comparison
                    strHTML = LoadContent93POCommission(str0ContentID)
                Case "CS94"             ' Commission Periodic Projection
                    strHTML = LoadContent94POCommissionProjection(str0ContentID)
                Case "CS95"             ' Commission Receipt Periodic Comparison
                    strHTML = LoadContent95POCommissionReceiptComparison(str0ContentID)
                Case "CS96"             ' PO Growth Comparison
                    strHTML = LoadContent96POGrowthComparison(str0ContentID)
            End Select
            If Trim(strHTML) = "" Then strHTML = "&nbsp;Content not registered.<br /><br />Could not load the information."
            ' ------------------------------------------------------------
            Return strHTML
        End Function


        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveQuickAccessSelectionSetting(ByVal str0FormID As String, ByVal str0ContentID As String, ByVal strToSave As String) As String
            ' --- Initialize Variables -----------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            ' ------------------------------------------------------------

            ' --- Save Data ----------------------------------------------
            If Not FrontObject.SaveSelectionCriteriaSetting(str0FormID, str0ContentID, strToSave) Then Return ""
            ' ------------------------------------------------------------

            SaveQuickAccessSelectionSetting = BuildQuickAccessURL(str0FormID, str0ContentID)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ResetQuickAccessSelectionSetting(ByVal str0FormID As String, ByVal str0ContentID As String) As String
            ' --- Initialize Variables -----------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            ' ------------------------------------------------------------

            ' --- Save Data ----------------------------------------------
            If Not FrontObject.ResetQuickAccessSelectionSetting(str0FormID, str0ContentID) Then Return ""
            ' ------------------------------------------------------------

            Return "Success"
        End Function
        Public Function BuildQuickAccessURL(ByVal str00FormID As String, ByVal str00ContentID As String) As String
            Dim intURLLoop, intParamInfoPOS As Integer
            Dim strURL, strRepID, strParamInfo, strParamText As String
            Dim arrParamInfo(119), arrParamText(39) As String
            Dim dtObj As DataTable

            strURL = "" : strRepID = "" : strParamInfo = "" : strParamText = ""
            ' --- Build URL ----------------------------------------------
            Select Case Trim(str00ContentID)
                Case "CS01"             ' Sample Request - Quick Search
                    strRepID = "010"
                    strURL = "Sampling/SmplNav.aspx?OptionID=301006000" _
                        & Chr(253) & "1" & Chr(253) & "" & Chr(253) & "301006000" & Chr(253) & "D"
                Case "CS02"             ' PO - Quick Search
                    strRepID = "009"
                    strURL = "PO/PONav.aspx?OptionID=301015000&POMode=0&POTypes=900011" _
                        & Chr(253) & "1" & Chr(253) & "" & Chr(253) & "301015000" & Chr(253) & "D"
                Case "CS03"             ' Vendor PO - Quick Search
                    strRepID = "009"
                    strURL = "PO/PONav.aspx?OptionID=302015000&POMode=0&POTypes=900012" _
                        & Chr(253) & "1" & Chr(253) & "" & Chr(253) & "302015000" & Chr(253) & "D"
                Case "CS04"             ' Shipping Invoice- Quick Search
                    strRepID = "021"
                    strURL = "Shipping/InvoiceNav.aspx?OptionID=301031000" _
                        & Chr(253) & "1" & Chr(253) & "" & Chr(253) & "301031000" & Chr(253) & "D"
            End Select
            ' ------------------------------------------------------------

            ' --- Build URL ----------------------------------------------
            dtObj = FrontObject.GetFormConfigObjectDetail(str00FormID, str00ContentID, "ParamInfoPOS > 0")
            ' ------------------------------------------------------------

            ' --- Build Param Info ---------------------------------------
            arrParamInfo(0) = strRepID
            For intURLLoop = 0 To dtObj.Rows.Count - 1
                intParamInfoPOS = dtObj.Rows(intURLLoop).Item("ParamInfoPOS")
                If intParamInfoPOS < 119 Then
                    arrParamInfo(intParamInfoPOS) = dtObj.Rows(intURLLoop).Item("DefaultValue")
                    If intParamInfoPOS > 80 And Trim(arrParamInfo(intParamInfoPOS)) <> "" Then
                        arrParamText(intParamInfoPOS - 81) = dtObj.Rows(intURLLoop).Item("DefaultValue1")
                    End If
                    If dtObj.Rows(intURLLoop).Item("ObjType") = "CBOP" Then
                        arrParamInfo(2) = CommonFxn.DateCheck.ConvertDateFormat(dtObj.Rows(intURLLoop).Item("DefaultValue2"), 1, intDtFormat)
                        arrParamInfo(3) = CommonFxn.DateCheck.ConvertDateFormat(dtObj.Rows(intURLLoop).Item("DefaultValue3"), 1, intDtFormat)
                    ElseIf dtObj.Rows(intURLLoop).Item("ObjType") = "CBOD" Then
                        arrParamInfo(1) = CommonFxn.DateCheck.ConvertDateFormat(dtObj.Rows(intURLLoop).Item("DefaultValue2"), 1, intDtFormat)
                    ElseIf dtObj.Rows(intURLLoop).Item("ObjType") = "DTP" Then
                        arrParamInfo(4) = CommonFxn.DateCheck.ConvertDateFormat(dtObj.Rows(intURLLoop).Item("DefaultValue1"), 1, intDtFormat)
                    End If
                End If
            Next
            ' ------------------------------------------------------------

            ' --- Update User Selection ----------------------------------
            strParamInfo = FrontObject.BuildArrayToString(arrParamInfo)
            strParamText = FrontObject.BuildArrayToString(arrParamText)
            FrontObject.SaveUserSelection(strRepID, strParamInfo, strParamText)
            ' ------------------------------------------------------------
            Return strURL
        End Function
        Private Function LoadContent51POStat(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph51' name='ifrGraph51' frameborder='no' " _
                & " width='750px' height='420px' " _
                & " src='DashboardGraph.aspx?ContentID=51'></iframe></center>"
            Return strDisplayString
        End Function
        Private Function LoadContent81PO(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph81' name='ifrGraph81' frameborder='no' " _
                & " width='850px' height='460px' " _
                & " src='DashboardGraph.aspx?ContentID=81'></iframe></center>"
            Return strDisplayString
        End Function
        Private Function LoadContent93POCommission(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph93' name='ifrGraph93' frameborder='no' " _
                & " width='850px' height='460px' " _
                & " src='DashboardGraph.aspx?ContentID=93'></iframe></center>"
            Return strDisplayString
        End Function
        Private Function LoadContent94POCommissionProjection(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph94' name='ifrGraph94' frameborder='no' " _
                & " width='850px' height='460px' " _
                & " src='DashboardGraph.aspx?ContentID=94'></iframe></center>"
            Return strDisplayString
        End Function
        Private Function LoadContent95POCommissionReceiptComparison(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph95' name='ifrGraph95' frameborder='no' " _
                & " width='850px' height='460px' " _
                & " src='DashboardGraph.aspx?ContentID=95'></iframe></center>"
            Return strDisplayString
        End Function
        Private Function LoadContent96POGrowthComparison(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph96' name='ifrGraph96' frameborder='no' " _
                & " width='850px' height='460px' " _
                & " src='DashboardGraph.aspx?ContentID=96'></iframe></center>"
            Return strDisplayString
        End Function
        Private Function LoadContent56POModLog(ByVal str00ContentID As String) As String
            Dim strQry, strDisplayString As String
            strDisplayString = ""

            strDisplayString = "No Purchase Orders are Modified "

            Return strDisplayString
        End Function
        Private Function LoadContent61ReportSubSystem(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = FrontObject.DisplayReportSubSystem()
            Return strDisplayString
        End Function
        Private Function LoadContent62FundFlowOperational(ByVal str00ContentID As String) As String
            Dim strQry, strDisplayString As String
            strDisplayString = ""

            strDisplayString = "No Fund Flow"

            Return strDisplayString
        End Function
        Private Function LoadContent71CommentLog(ByVal str00ContentID As String) As String
            Dim strQry, strDisplayString As String
            strDisplayString = ""

            strDisplayString = "No Fund Flow"

            Return strDisplayString
        End Function
        Private Function LoadContent51PO2Ship(ByVal str00ContentID As String) As String
            Dim strQry, strDisplayString As String
            strDisplayString = ""

            strDisplayString = "NO Purchase Order pending to ship"

            Return strDisplayString
        End Function
        Private Function LoadContent91Commission(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph91' name='ifrGraph91' frameborder='no' " _
                & " width='750px' height='420px' " _
                & " src='DashboardGraph.aspx?ContentID=91'></iframe></center>"
            Return strDisplayString
        End Function
        Private Function LoadContent92Invoice(ByVal str00ContentID As String) As String
            Dim strDisplayString As String
            strDisplayString = "<center><iframe id='ifrGraph92' name='ifrGraph92' frameborder='no' " _
                & " width='750px' height='420px' " _
                & " src='DashboardGraph.aspx?ContentID=92'></iframe></center>"
            Return strDisplayString
        End Function
#End Region

#Region " Quick Links "
        Private Function LoadContentQuickLink(ByVal str00ContentID As String) As String
            Dim dt As DataTable
            Dim intLoop As Integer
            Dim strDisplayString, strURL As String
            Dim blnPutLineBelow As Boolean
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, str00ContentID)

            ' == Load Selected Options ================================================================================
            ' Load Shortcuts for Logged in User
            dt = FrontObject.LoadShortcutMenu(CommonFxn.User.ID, CommonFxn.User.ID)

            ' Load Shortcuts for the Community
            If dt.Rows.Count < 1 Then dt = FrontObject.LoadShortcutMenu(CommonFxn.User.ID)

            ' No Shortcuts Menu Required
            If dt.Rows.Count < 1 Then Return "-- None --"
            ' ----------------------------------------------------------------
            ' =========================================================================================================

            ' ====================== Put Shortcut Menu ==================================================================
            strDisplayString = "<table width='100%' border='0' cellpadding='0' cellspacing='0'>" & vbNewLine
            ' -- Put Shortcut Menu Selected Otions ---------------------------
            For intLoop = 0 To dt.Rows.Count - 1
                If Trim(dt.Rows(intLoop).Item("OptionID")) <> "" Then
                    If intLoop = dt.Rows.Count - 1 Then
                        blnPutLineBelow = True
                    Else
                        blnPutLineBelow = Trim(dt.Rows(intLoop + 1).Item("OptionID")) = ""
                    End If

                    strURL = dt.Rows(intLoop).Item("FormName") & IIf(Trim(dt.Rows(intLoop).Item("Param")) = "", "", "?" & dt.Rows(intLoop).Item("Param"))

                    strDisplayString &= "<tr>" & vbNewLine
                    strDisplayString &= "<td width='1%' align='center' valign='middle' class='" & IIf(blnPutLineBelow, " GroupBorderBottom", "") & "'>&nbsp;»&nbsp;</td>" & vbNewLine
                    strDisplayString &= "<td width='99%' align='left' valign='middle' class='" & IIf(blnPutLineBelow, " GroupBorderBottom", "") & "'>" & vbNewLine
                    strDisplayString &= "<A class='AncHomePage' href='javascript:OpenFormParam(" & Chr(34) & strURL & Chr(34) & "," & dt.Rows(intLoop).Item("OpenMode") & ", " & Chr(34) & Replace(strUserParam, "'", "&#39;") & Chr(34) & ", " & Chr(34) & dt.Rows(intLoop).Item("OptionID") & Chr(34) & ")'>" & dt.Rows(intLoop).Item("OptionName") & "</a>" & vbNewLine
                    strDisplayString &= "</td>" & vbNewLine
                End If
            Next
            ' ----------------------------------------------------------------

            ' -- Put Navigation Otions ---------------------------------------
            dt = FrontObject.GetNavConfigData("04")
            For intLoop = 0 To dt.Rows.Count - 1
                If dt.Rows(intLoop).Item("IsURLChanged") > 0 Then
                    strURL = "javascript:LoadLink(91," & Chr(34) & dt.Rows(intLoop).Item("URLDescr") & Chr(34) & ")"
                Else
                    strURL = Replace(dt.Rows(intLoop).Item("URLDescr"), "##USER##", Chr(34) & CommonFxn.User.ID & Chr(34))
                End If

                strDisplayString &= "<tr>" & vbNewLine
                strDisplayString &= "<td width='1%' align='center' valign='middle' class=''>&nbsp;»&nbsp;</td>" & vbNewLine
                strDisplayString &= "<td width='99%' align='left' valign='middle' class=''>" & vbNewLine
                strDisplayString &= "<a class='AncHomePage' href='" & Replace(Trim(strURL), "'", "&#39;") & "'>" & Replace(Trim(dt.Rows(intLoop).Item("CaptionName")), "'", "&#39;") & "</a>" & vbNewLine
                strDisplayString &= "</td>" & vbNewLine
            Next
            ' ----------------------------------------------------------------

            strDisplayString &= "</table>" & vbNewLine
            ' ===========================================================================================================

            Return strDisplayString
        End Function
#End Region

#Region " File Cabinat "
        Private Function LoadContentFileCabinet(ByVal str00ContentID As String) As String
            Dim dt As DataTable
            Dim intLoop As Integer
            Dim strDisplayString, strValue, strValue1 As String
            Dim intExShowNoShow As FrontCommon.FormContentShow

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, str00ContentID)

            ' == Load Data ============================================================================================
            strQry = "Select pGenRowID as pRowID, " & _
                " MainDescr + (Case When NumVal1 > 0 Then ' [' + LTrim(Str(NumVal1,10,0)) + ' KB]' Else '' End) As EnclName, " & _
                " ISNULL(ImageName,'') As ImageName, ISNULL(ImageExtn,'') As ImageExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(ImageExtn)),'') As FileIcon " & _
                " From GenMst " & _
                " Where GenID = '245' And recEnable = 1 " & _
                " Order by MainDescr, pGenRowID "
            ds = CommonFxn.GetData(strQry)
            dt = ds.Tables(0)
            If dt.Rows.Count < 1 Then Return "-- Empty --"
            ' =========================================================================================================

            ' == Display Data =========================================================================================
            strDisplayString = "<table cellspacing='0' cellpadding='2' width='100%' border='0'>" & vbNewLine
            For intLoop = 0 To dt.Rows.Count - 1
                strDisplayString &= "<tr>" & vbNewLine
                strDisplayString &= "<td width='1%' align='left' valign='middle' class='BorderTop'>" & vbNewLine

                If Trim(dt.Rows(intLoop).Item("FileIcon")) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dt.Rows(intLoop).Item("FileIcon"))
                Else
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_preview.gif"
                End If
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dt.Rows(intLoop).Item("ImageName"))
                strDisplayString &= "<img style='CURSOR: pointer' alt='" & UCase(Trim(dt.Rows(intLoop).Item("ImageExtn"))) & " document' " _
                    & " src='" & strValue & "' onclick='OpenDownload(" & Chr(34) & strValue1 & Chr(34) & ")' />" & vbNewLine
                strDisplayString &= "</td>" & vbNewLine
                strDisplayString &= "<td width='99%' align='left' valign='middle' class='BorderTop'>" & vbNewLine
                strDisplayString &= "<a class='questions' href='javascript:OpenDownload(" & Chr(34) & strValue1 & Chr(34) & ")'>" & dt.Rows(intLoop).Item("EnclName") & "</a>" & vbNewLine
                strDisplayString &= "</td>" & vbNewLine
                strDisplayString &= "</tr>" & vbNewLine
            Next
            strDisplayString &= "</table>" & vbNewLine
            ' ----------------------------------------------------------

            Return strDisplayString
        End Function
#End Region

#Region " Alerts  & Exceptions "
        Private Function LoadContentAlertNException(ByVal str00ContentID As String) As String
            Dim intRowLoop, intColLoop, intColCount As Integer
            Dim intActivityCount, intCellValue, intExceptionRowTotal, intExceptionTotals(8) As Integer
            Dim strDisplayString, strActivityTypeID, strActivityID, strActivityDescr, _
                    strSubActMainID, strSubActivityID, strActivityDs, strSubActivityDs, strColumnVisibility, strAnchorString, strQry1, strSysQry As String
            Dim dtTnA As DataTable
            Dim dRow() As DataRow
            Dim RepFxn As New ReportFxn(CommonFxn)
            Dim intExShowNoShow2 As FrontCommon.FormContentShow

            '' == Load Data ============================================================================================
            'strQry = RepFxn.BuildExceptionsQuery()
            'strQry1 = RepFxn.BuildExceptionsQuery("1")
            'strSysQry = RepFxn.BuildSysExceptionsQuery("1")
            ''strQry = " Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, " & _
            ''    " gdActivity.MainDescr As ActivityDescr, tbl.ExceptionType, Count(*) As ExceptionCount " & _
            ''    " From (" & strQry & ") tbl " & _
            ''    " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
            ''    " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID " & _
            ''    " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, gdActivity.MainDescr, tbl.ExceptionType " & _
            ''    " Order by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, gdActivity.MainDescr, tbl.ExceptionType "
            'strQry = " Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
            '    " ActivityDescr = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
            '    " gdActivity.MainDescr As ActivityDs, ISNULL(gdSubAct.SubDescr,'') As SubActivityDs, " & _
            '    " ISNULL(gdSubAct.MainID,'') As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount " & _
            '    " From (" & strQry & ") tbl " & _
            '    " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
            '    " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID And ISNULL(sys.ActivityHCID,'') = ISNULL(tbl.SubActivityID,'') " & _
            '    " Left join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = tbl.SubActivityID " & _
            '    " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, gdActivity.MainDescr, ISNULL(gdSubAct.SubDescr,''), " & _
            '    "       sys.SeqNo, tbl.ActivityID, tbl.SubActivityID, ISNULL(gdSubAct.MainID,''), tbl.ExceptionType, " & _
            '    "       lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End) "

            'strQry &= "Union Select sys.SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
            '  " ActivityDescr = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
            '  " gdActivity.MainDescr As ActivityDs, ISNULL(gdSubAct.SubDescr,'') As SubActivityDs, " & _
            '  " ISNULL(gdSubAct.MainID,'') As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount " & _
            '  " From (" & strQry1 & ") tbl " & _
            '  " inner join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
            '  " inner join sysAlertConfig sys on sys.AlertType = tbl.ActivityTypeID And sys.ActivityGenID = tbl.ActivityID And ISNULL(sys.ActivityHCID,'') = ISNULL(tbl.SubActivityID,'') " & _
            '  " Left join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = tbl.SubActivityID " & _
            '  " Group by tbl.ActivityTypeID, tbl.ActivityTypeDescr, gdActivity.MainDescr, ISNULL(gdSubAct.SubDescr,''), " & _
            '  "       sys.SeqNo, tbl.ActivityID, tbl.SubActivityID, ISNULL(gdSubAct.MainID,''), tbl.ExceptionType, " & _
            '  "       lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End) "

            'strQry &= "Union Select '1' SeqNo, tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,'') As SubActivityID, " & _
            '    " sysA.MainDescr ActivityDescr , " & _
            '    " sysA.MainDescr As ActivityDs, ISNULL(sysA.Abbrv,'') As SubActivityDs, " & _
            '    " '' As SubActMainID, tbl.ExceptionType, Count(*) As ExceptionCount  " & _
            '    "  from (" & strSysQry & ") tbl Inner Join sysAlertActivity sysA on lTRim(Rtrim(sysA.mainID))=lTRim(Rtrim(tbl.ActivityiD)) " & _
            '    " Group By tbl.ActivityTypeID, tbl.ActivityTypeDescr, tbl.ActivityID, ISNULL(tbl.SubActivityID,''), " & _
            '    " sysA.MainDescr , sysA.MainDescr, ISNULL(sysA.Abbrv,''),  tbl.ExceptionType " & _
            '    " Order by tbl.ActivityTypeID, tbl.ActivityTypeDescr, sys.SeqNo, tbl.ActivityID, ActivityDescr, tbl.ExceptionType "

            ds = CommonFxn.GetData(FrontObject.BuildAlertNExceptionQuery())
            If IsNothing(ds) Then Return "-- None --"
            dtTnA = ds.Tables(0)
            If dtTnA.Rows.Count < 1 Then Return "-- None --"
            dtFormConfig = FrontObject.GetFormConfig(strFormID)
            ' =========================================================================================================

            ' == Display Data =========================================================================================
            strDisplayString = ""
            While intRowLoop < dtTnA.Rows.Count
                strActivityTypeID = dtTnA.Rows(intRowLoop).Item("ActivityTypeID")
                intExShowNoShow2 = FrontObject.GetFormConfig(dtFormConfig, "AlertNException" & strActivityTypeID)
                intActivityCount = 0

                ' --- Build Column Visibilility Logic ------------------------
                strColumnVisibility = GetColumnVisibility(dtTnA, strActivityTypeID)
                intColCount = Len(Trim(Replace(strColumnVisibility, "0", "")))
                ' ------------------------------------------------------------

                'strDisplayString &= "<tr id='exAlertNException' name='exAlertNException' " _
                '    & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>" & vbNewLine
                'strDisplayString &= "<td colspan='6' align='center' valign='top' class='GroupBorderLeft GroupBorderTop GroupBorderRight'>" & vbNewLine
                strDisplayString &= "<table width='100%' border='0' cellpadding='2' cellspacing='0'>" & vbNewLine

                ' --- Put Column Heading -------------------------------------
                strDisplayString &= "<tr>" & vbNewLine
                strDisplayString &= "<td nowrap width='1%' align='left' valign='middle' class='GroupBorderTop silver'>" & vbNewLine
                strDisplayString &= "<img style='cursor: pointer' " & _
                        " onclick='ShowTree(" & Chr(34) & "AlertNException" & strActivityTypeID & "" & Chr(34) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                & "/sysImages/" & IIf(intExShowNoShow2 = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                        " name='exImgAlertNException" & strActivityTypeID & "' id='exImgAlertNException" & strActivityTypeID & "' />" & vbNewLine
                strDisplayString &= "</td>" & vbNewLine
                strDisplayString &= "<td align='left' valign='middle' class='GroupBorderTop BorderRight silver questions Bold'>" & vbNewLine
                strDisplayString &= "<a class='questions Bold' href='javascript:ShowTree(" & Chr(34) & "AlertNException" & strActivityTypeID & Chr(34) & ")'>" & vbNewLine
                strDisplayString &= "<span class='XXSmall'>" & dtTnA.Rows(intRowLoop).Item("ActivityTypeDescr") & "</span>" & vbNewLine
                If strActivityTypeID = "045" Then
                    strDisplayString &= "<br /><span class='NinePX'>" & IIf(CommonFxn.User.UserPreferences.Item("AlertLevel") = 2, "[SKU / Item level]", IIf(CommonFxn.User.UserPreferences.Item("AlertLevel") = 1, "[PO level]", "PO+SKU level<br />[Order-line]")) & "</span>" & vbNewLine
                End If
                strDisplayString &= "</a></td>" & vbNewLine
                For intColLoop = 0 To 8
                    intExceptionTotals(intColLoop) = 0
                    If Val(Mid(strColumnVisibility, intColLoop + 1, 1)) > 0 Then
                        strDisplayString &= "<td id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: " & IIf(intExShowNoShow2 = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                            & " style='width: 1%' align='right' valign='bottom' " _
                            & " class='GroupBorderTop BorderRight questext2 Bold XXSmall " & IIf(intColLoop < 4 Or intColLoop = 7, "bg2", "bg1") & "'>" & vbNewLine
                        If strActivityTypeID = "048" Then
                            strDisplayString &= "&nbsp;" & vbNewLine
                        Else
                            strDisplayString &= "<img src='sysImages/AlertColHd" & IIf(intColLoop = 8, 1, IIf(intColLoop = 7, 0, IIf(intColLoop > 3, intColLoop - 3, intColLoop))) & ".gif'>" & vbNewLine
                        End If
                        strDisplayString &= "</td>" & vbNewLine
                    End If
                Next
                If intColCount > 1 Then
                    strDisplayString &= "<td id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: " & IIf(intExShowNoShow2 = FrontCommon.FormContentShow.Expand, "", "none") & "' " _
                            & " style='width: 1%' align='right' valign='bottom' class='GroupBorderTop BorderLeftWhite silver questions Bold XXSmall SmallCaps'>" & vbNewLine
                    strDisplayString &= "<img src='sysImages/AlertColHd9.gif'>" & vbNewLine
                    strDisplayString &= "</td>" & vbNewLine
                End If
                strDisplayString &= "</tr>" & vbNewLine
                ' ------------------------------------------------------------

                Do While intRowLoop < dtTnA.Rows.Count
                    If strActivityTypeID <> dtTnA.Rows(intRowLoop).Item("ActivityTypeID") Then Exit Do

                    strActivityID = dtTnA.Rows(intRowLoop).Item("ActivityID")
                    strActivityDescr = dtTnA.Rows(intRowLoop).Item("ActivityDescr")

                    strActivityDs = dtTnA.Rows(intRowLoop).Item("ActivityDs")
                    strSubActMainID = dtTnA.Rows(intRowLoop).Item("SubActMainID")
                    strSubActivityID = dtTnA.Rows(intRowLoop).Item("SubActivityID")
                    strSubActivityDs = dtTnA.Rows(intRowLoop).Item("SubActivityDs")
                    intActivityCount += 1 : intExceptionRowTotal = 0

                    ' --- Put Row ------------------------------------------------
                    strDisplayString &= "<tr id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: " & IIf(intExShowNoShow2 = FrontCommon.FormContentShow.Expand, "", "none") & "'>" & vbNewLine
                    strDisplayString &= "<td colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2'>" & vbNewLine
                    strDisplayString &= dtTnA.Rows(intRowLoop).Item("ActivityDescr") & vbNewLine
                    strDisplayString &= "</td>" & vbNewLine
                    For intColLoop = 0 To 8
                        If Val(Mid(strColumnVisibility, intColLoop + 1, 1)) > 0 Then
                            dRow = dtTnA.Select("ActivityTypeID = '" & strActivityTypeID & "' " & _
                                    " And ActivityID = '" & strActivityID & "' " & _
                                    " And SubActivityID = '" & strSubActivityID & "' " & _
                                    " And ExceptionType = " & intColLoop & " ")
                            intCellValue = 0
                            If dRow.Length > 0 Then intCellValue = dRow(0).Item("ExceptionCount")
                            intExceptionRowTotal += intCellValue
                            intExceptionTotals(intColLoop) += intCellValue

                            strDisplayString &= "<td style='width: 1%' align='right' valign='bottom' class='BorderRight BorderTop " & IIf(intColLoop < 4 Or intColLoop = 7, "bg2", "bg1") & "'>" & vbNewLine
                            strAnchorString = ""
                            If intCellValue > 0 Then
                                strAnchorString = "href='javascript:OpenException(" _
                                    & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                    & Chr(34) & strActivityID & Chr(34) & ", " _
                                    & Chr(34) & Replace(strActivityDs, "'", "") & Chr(34) & ", " _
                                    & Chr(34) & strSubActMainID & Chr(34) & ", " _
                                    & Chr(34) & strSubActivityID & Chr(34) & ", " _
                                    & Chr(34) & Replace(strSubActivityDs, "'", "") & Chr(34) & ", " _
                                    & Format(intColLoop, "0") & ")'"
                            End If
                            strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                            strDisplayString &= Format(intCellValue, "0") & vbNewLine
                            strDisplayString &= "</a></td>" & vbNewLine
                        End If
                    Next
                    If intColCount > 1 Then
                        strDisplayString &= "<td style='width: 1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite silver questions Bold XXSmall'>" & vbNewLine
                        strAnchorString = ""
                        If intExceptionRowTotal > 0 Then
                            strAnchorString = "href='javascript:OpenException(" _
                                & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                & Chr(34) & strActivityID & Chr(34) & ", " _
                                & Chr(34) & Replace(strActivityDescr, "'", "") & Chr(34) & ", " _
                                & Chr(34) & strSubActMainID & Chr(34) & ", " _
                                & Chr(34) & strSubActivityID & Chr(34) & ", " _
                                & Chr(34) & Replace(strSubActivityDs, "'", "") & Chr(34) & ", " _
                                & "9" & ")'"
                        End If
                        strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                        strDisplayString &= Format(intExceptionRowTotal, "0") & vbNewLine
                        strDisplayString &= "</a></td>" & vbNewLine
                    End If
                    strDisplayString &= "</tr>" & vbNewLine
                    ' ------------------------------------------------------------

                    Do While intRowLoop < dtTnA.Rows.Count
                        If strActivityTypeID <> dtTnA.Rows(intRowLoop).Item("ActivityTypeID") _
                                Or strActivityID <> dtTnA.Rows(intRowLoop).Item("ActivityID") _
                                Or strSubActivityID <> dtTnA.Rows(intRowLoop).Item("SubActivityID") Then Exit Do
                        intRowLoop += 1
                    Loop
                Loop

                ' --- Put Total ----------------------------------------------
                If intActivityCount > 1 Then
                    strDisplayString &= "<tr id='exAlertNException" & strActivityTypeID & "' name='exAlertNException" & strActivityTypeID & "' " _
                            & " style='display: " & IIf(intExShowNoShow2 = FrontCommon.FormContentShow.Expand, "", "none") & "'>" & vbNewLine
                    strDisplayString &= "<td colspan='2' align='left' valign='middle' class='BorderRight BorderTop questext2 Bold XXSmall'>" & vbNewLine
                    strDisplayString &= "Total: " & vbNewLine
                    strDisplayString &= "</td>" & vbNewLine
                    intExceptionRowTotal = 0
                    For intColLoop = 0 To 8
                        If Val(Mid(strColumnVisibility, intColLoop + 1, 1)) > 0 Then
                            intExceptionRowTotal += intExceptionTotals(intColLoop)

                            strDisplayString &= "<td style='width: 1%' align='right' valign='bottom' class='BorderRight BorderTop questions Bold XXSmall " & IIf(intColLoop < 4 Or intColLoop = 7, "bg2", "bg1") & "'>" & vbNewLine
                            strAnchorString = ""
                            If intExceptionTotals(intColLoop) > 0 Then
                                strAnchorString = "href='javascript:OpenException(" _
                                    & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Chr(34) & "" & Chr(34) & ", " _
                                    & Format(intColLoop, "0") & ")'"
                            End If
                            strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                            strDisplayString &= Format(intExceptionTotals(intColLoop), "0") & vbNewLine
                            strDisplayString &= "</a></td>" & vbNewLine
                        End If
                    Next
                    If intColCount > 1 Then
                        strDisplayString &= "<td style='width: 1%' align='right' valign='middle' class='BorderLeftWhite BorderTopWhite silver questions Bold XXSmall'>" & vbNewLine
                        strAnchorString = ""
                        If intExceptionRowTotal > 0 Then
                            strAnchorString = "href='javascript:OpenException(" _
                                & Chr(34) & strActivityTypeID & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & Chr(34) & "" & Chr(34) & ", " _
                                & "9" & ")'"
                        End If
                        strDisplayString &= "<a class='questions XXSmall' " & strAnchorString & ">" & vbNewLine
                        strDisplayString &= Format(intExceptionRowTotal, "0") & vbNewLine
                        strDisplayString &= "</a></td>" & vbNewLine
                    End If
                    strDisplayString &= "</tr>" & vbNewLine
                End If
                ' ------------------------------------------------------------
                'strDisplayString &= "<tr><td colspan='9' class='FourPX'>&nbsp;</td></tr>")
                strDisplayString &= "</table>" & vbNewLine
                ' strDisplayString &= "</td></tr>" & vbNewLine
            End While
            ' =========================================================================================================

            Return strDisplayString
        End Function
        Private Function GetColumnVisibility(ByVal dt As DataTable, ByVal strActTypeID As String) As String
            Dim i As Integer
            Dim strColumns As String
            Dim dRow() As DataRow

            strColumns = ""
            For i = 0 To 8
                dRow = dt.Select("ActivityTypeID = '" & strActTypeID & "' And ExceptionType = " & i & " ")
                strColumns &= IIf(dRow.Length > 0, "1", "0")
            Next
            Return strColumns
        End Function
#End Region

#Region " Attention "
        Public Sub LoadAttention()
            If Not CommonFxn.GetOption("900052") Then Exit Sub
            LoadPanel("Attention", "Attention", "ConfigAttentions(" & Chr(34) & "DASHBOARDATTENTION" & Chr(34) & "," & Chr(34) & "Attention" & Chr(34) & "," & Chr(34) & CommonFxn.User.ID & Chr(34) & ")")
        End Sub
        Public Function LoadContentAttentionCount(ByVal str00ContentID As String, ByVal int00ForceReload As Int16) As String
            Dim intLoop As Integer
            Dim strDisplayString, strQuery, strValue As String
            Dim ds As DataSet

            ' --- Re-calculate Counts ------------------------------------
            If int00ForceReload = 1 Then
                CommonFxn.ExecuteSP("DA_LoadUsers", "@RecProcUserID", "" & CommonFxn.User.ID & "")
            End If
            ' ------------------------------------------------------------

            '' --- Load Attention Count -----------------------------------
            'strQuery = " Select distinct sys.ContentID, ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) As ShowNoShow, " & _
            '    " ISNULL(ur.SeqNo,ISNULL(DefUr.SeqNo,sys.SeqNo)) As SeqNo, sys.ContentType, " & _
            '    " atVal.UserID, atVal.Icon, atVal.Html, atVal.AttnValues, atVal.Message, atVal.URL, atVal.Image, " & _
            '    " DateDiff(d, DateAdd(ss," & CommonFxn.User.TimeDiff & ",atVal.recDt), getdate() ) recDayDiff, atVal.recDt " & _
            '    " From sysFormConfig sys " & _
            '    " Inner Join userRight ua on ua.OptionID = sys.OptionID And ua.UserID = '" & CommonFxn.User.ID & "' " & _
            '    " Inner Join OptionTable opt on opt.OptionID = sys.OptionID " & _
            '    " Left Join userFormConfig DefUr on DefUr.FormID = sys.FormID And DefUr.ContentID = sys.ContentID And DefUr.pUserID is null " & _
            '    " Left Join userFormConfig ur on ur.FormID = sys.FormID And ur.ContentID = sys.ContentID And ur.pUserID = '" & CommonFxn.User.ID & "' " & _
            '    " Inner Join DashboardAttention atVal on atVal.FormID = sys.FormID And atVal.ContentID = sys.ContentID " & _
            '    " 			And ( (sys.ContentType = 0 And ISNULL(atVal.UserID,'') = '" & CommonFxn.User.ID & "') " & _
            '    " 					Or (sys.ContentType = 1 And atVal.UserID is null) ) " & _
            '    " Where sys.FormID = 'DASHBOARDATTENTION' And ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) > 0 " & _
            '    "       And (ISNULL(ur.ShowNoShow,ISNULL(DefUr.ShowNoShow,sys.ShowNoShow)) > 1 Or atVal.AttnValues > 0) " & _
            '    "       /* And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " */ " & _
            '    "       /* And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 */ " & _
            '    " Order by SeqNo, sys.ContentID "
            'ds = CommonFxn.GetData(strQuery)
            ds = CommonFxn.GetData(FrontObject.BuildAttentionCountQuery())

            If IsNothing(ds) Then Return "-- None --"
            If ds.Tables(0).Rows.Count < 1 Then Return "-- None --"
            ' ------------------------------------------------------------

            ' === Format Count ==============================================================================
            strDisplayString = "<table width='100%' border='0' cellpadding='2' cellspacing='0'>" & vbNewLine

            ' --- Display Password Expiry --------------------------------
            strDisplayString &= GetPasswordExpiry()
            ' ------------------------------------------------------------

            ' --- Display Attention Count --------------------------------
            For intLoop = 0 To ds.Tables(0).Rows.Count - 1
                'If ds.Tables(0).Rows(intLoop).Item("ShowNoShow") > 1 Or ds.Tables(0).Rows(intLoop).Item("AttnValues") > 0 Then
                If ds.Tables(0).Rows(intLoop).Item("recDayDiff") > 0 Then
                    strValue = Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "d-MMM")
                Else
                    strValue = Format(ds.Tables(0).Rows(intLoop).Item("recDt"), "h:mm tt")
                End If

                strDisplayString &= "<tr title='As of: " & strValue & "'>" & vbNewLine
                strDisplayString &= "<td width='1%' valign='top' align='right' class='BorderTop'>" & vbNewLine
                If Trim(ds.Tables(0).Rows(intLoop).Item("Image")) <> "" Then
                    strDisplayString &= "<img src='" & Replace(Trim(ds.Tables(0).Rows(intLoop).Item("Image")), "@@PATH@@", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)) & "'></img>" & vbNewLine
                ElseIf Val(ds.Tables(0).Rows(intLoop).Item("Icon")) > 0 Then
                    strDisplayString &= "<img src='" & FrontObject.GetIconInt(Val(Trim(ds.Tables(0).Rows(intLoop).Item("Icon")))) & "' />" & vbNewLine
                Else
                    strDisplayString &= "&nbsp;" & vbNewLine
                End If
                strDisplayString &= "</td>" & vbNewLine

                strDisplayString &= "<td width='99%' valign='top' align='left' class='BorderTop questions'>" & vbNewLine
                strDisplayString &= "" & Replace(Trim(ds.Tables(0).Rows(intLoop).Item("HTML")), "@@PATH@@", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)) & "" & vbNewLine
                strDisplayString &= "</td></tr>" & vbNewLine
                'End If
            Next
            ' ------------------------------------------------------------

            strDisplayString &= "</table>" & vbNewLine
            ' ===============================================================================================

            Return strDisplayString
        End Function
        Private Function GetPasswordExpiry() As String
            If Not CommonFxn.User.LoggedIn Or CommonFxn.User.UserPreferences.Item("PasswordExpired") < 1 Then Return ""


            Dim strInnerHTML, strValue, strValue1 As String

            strInnerHTML = "<tr>" & vbNewLine
            strInnerHTML &= "<td width='1%' align='left' valign='top' class='BorderTop'>" & vbNewLine
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/key.gif"
            strValue1 = "javascript:LoadLink(4," & Chr(34) & CommonFxn.User.ID & Chr(34) & ")"
            strInnerHTML &= "<img style='cursor: pointer' onclick='" & strValue1 & "' " & _
                    " alt='Change Password' src='" & strValue & "' />" & vbNewLine
            strInnerHTML &= "</td>" & vbNewLine
            strInnerHTML &= "<td width='99%' align='left' valign='middle' class='BorderTop  questions'>" & vbNewLine
            strInnerHTML &= "<span class='ErrorMessage'>Password expired</span>"
            If CommonFxn.Company.Company.Item("GraceLogin") > 0 Then
                strInnerHTML &= "<br />Using " & Format(CommonFxn.User.UserPreferences.Item("GraceLoginConsumed"), "0") & "" _
                    & " of " & Format(CommonFxn.Company.Company.Item("GraceLogin"), "0") & " grace logins"
            End If
            strInnerHTML &= "<br /><a class='questions' href='" & strValue1 & ")'>"
            strInnerHTML &= "Change your password now</a>" & vbNewLine
            strInnerHTML &= "</td>" & vbNewLine
            strInnerHTML &= "</tr>" & vbNewLine
            ' =============================================================================================

            Return strInnerHTML
        End Function
        Public Function GetAttentionStringV1() As String
            Dim intLoop As Integer
            Dim strDisplayString As String
            Dim objAttention As New Attentions(CommonFxn)
            Dim AttnCollection As Collection

            AttnCollection = objAttention.LoadContentAttention


            strDisplayString = "<table width='100%' border='0' cellpadding='2' cellspacing='0'>" & vbNewLine
            For intLoop = 1 To AttnCollection.Count
                strDisplayString &= "<tr>"
                strDisplayString &= "<td width='1%' valign='top' align='right' class='BorderTop'>"
                If Trim(DirectCast(AttnCollection(intLoop), AttentionValues).Image) <> "" Then
                    strDisplayString &= "<img src='" & DirectCast(AttnCollection(intLoop), AttentionValues).Image & "'></img>"
                ElseIf Val(DirectCast(AttnCollection(intLoop), AttentionValues).Icon) > 0 Then
                    strDisplayString &= "<span style='Font-Family: Wingdings; Font-Size: x-small; color:'>" & Chr(DirectCast(AttnCollection(intLoop), AttentionValues).Icon) & "</span>"
                Else
                    strDisplayString &= "&nbsp;"
                End If
                strDisplayString &= "</td>"

                strDisplayString &= "<td width='99%' valign='top' align='left' class='BorderTop'>"
                strDisplayString &= "" & DirectCast(AttnCollection(intLoop), AttentionValues).HTML & ""
                strDisplayString &= "</td></tr>"
            Next
            strDisplayString &= "</table>" & vbNewLine

            Return strDisplayString
        End Function

#End Region
#End Region

#Region " Offline Inspection Send Intimation "
        ' This Region added by mohit on 28 Apr 2015 to automatically send Email after Login if (Offline Inspection Accepted and synchronized)
        ' Indian Inc Requirement

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Sub SendIntimation()

            Dim intInspectionMode, intInspectionPrintFormat, intVendorAcceptance, iReportFormat As Integer
            Dim dtHdr, dtItemHdr, dtEmail As DataTable
            Dim strQry As String = String.Empty
            Dim blnHtmlLinkEnable As Boolean
            Dim ds, DataSet As DataSet
            Dim POFxn As POClass

            ' ----- Initialize Objects -----------------------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            ' ------------------------------------------------------------------

            ' ----- Get Inspection List for which Email needs to be send -------
            strQry = "Select pRowID " & _
                " From QRFeedBackHdr hdr " & _
                " Where Sync_Status > 2 And VendorAcceptanceIntimation is null And Status in ('20','40','45','50','60','62','65')"
            ds = CommonFxn.GetData(strQry)
            If ds Is Nothing OrElse ds.Tables.Count < 1 OrElse ds.Tables(0).Rows.Count < 1 Then Exit Sub
            ' ------------------------------------------------------------------


            For i = 0 To ds.Tables(0).Rows.Count - 1

                ' -- Load QR Feedback Hdr Details -----------------------------------
                strQry = " SELECT QRHdr.pRowID, QRHdr.POType, QRHdr.InspectionDt, ISNULL(sysStatus.MainDescr,'') As StatusDescr, " & _
                    " ISNULL(QRHdr.ActivityID, '') as ActivityID, ISNULL(gdAct.MainDescr,'') As Activity, " & _
                    " ActivityAbbrv = (CASE WHEN ISNULL(gdAct.Abbrv,'') <> '' Then ISNULL(gdAct.Abbrv,'') ELSE ISNULL(gdAct.MainDescr,'') END), " & _
                    " ISNULL(QRHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                    " CustomerAbbrv = (CASE WHEN ISNULL(Cust.Abbrv,'') <> '' Then ISNULL(Cust.Abbrv,'') ELSE ISNULL(Cust.DisplayName,'') END), " & _
                    " ISNULL(QRHdr.CompanyID,'') as CompanyID, ISNULL(Co.DisplayName,'') as CompanyName, " & _
                    " ISNULL(QRHdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName,'') as Vendor, " & _
                    " VendorAbbrv = (CASE WHEN ISNULL(Ven.Abbrv,'') <> '' Then ISNULL(Ven.Abbrv,'') ELSE ISNULL(Ven.DisplayName,'') END), " & _
                    " ISNULL(QRHdr.VendorAddress, '') as VendorAddressID, ISNULL(VenAdd.DisplayName, '') as VendorAddress, QRHdr.VendorContact," & _
                    " ISNULL(shQR.UserName,'') As QR, ISNULL(sdQR.UserName,'') as Inspector, " & _
                    " ISNULL(QRHdr.VendorAcceptancePrintFormate,'') As VendorAcceptancePrintFormate, " & _
                    " ISNULL(QRHdr.InvoiceNo,'') As InvoiceNo, ISNULL(QRHdr.NextActivityID,'') As NextActivityID, QRHdr.NextActivityPlanDate, " & _
                    " ISNULL(QRHdr.InspectionMode,0) As InspectionMode, QRHdr.Status, QRHdr.recDt," & _
                    " OthIntimationQRHdrID = ISNULL((SELECT Max(QRInt.QRHdrID) " & _
                    "                       FROM QRPOIntimationDetails QRInt " & _
                    "                       INNER JOIN QRFeedBackHdr QRHdr2 ON QRHdr2.pRowID = QRInt.QRHdrID " & _
                    "                       WHERE ISNULL(QRInt.EmailID,'') <> '' " & _
                    "                           AND QRHdr2.CustomerID = QRHdr.CustomerID " & _
                    "                       	AND QRHdr2.VendorID = QRHdr.VendorID " & _
                    "                       	AND QRHdr2.pRowID <> QRHdr.pRowID),'') " & _
                    " FROM QRFeedbackHdr QRHdr " & _
                    " LEFT JOIN sysdata22 sysStatus On sysStatus.GenID = '36' And CONVERT(INT, sysStatus.MainID) = CONVERT(INT, QRHdr.Status) " & _
                    " LEFT JOIN AssoHeader Cust On Cust.pRowID = QRHdr.CustomerID " & _
                    " LEFT JOIN AssoHeader Co On CO.pRowID = QRHdr.CompanyID " & _
                    " LEFT JOIN AssoHeader Ven On Ven.pRowID = QRHdr.VendorID " & _
                    " LEFT JOIN AssoAddress VenAdd On VenAdd.pRowID = QRHdr.VendorAddress And VenAdd.AssoMainID = '02' " & _
                    " LEFT JOIN SubTeamHeader shQR ON shQR.pRowID = QRHdr.QRID " & _
                    " LEFT JOIN SubTeamDetail sdQR ON sdQR.pRowID = QRHdr.InspectorID " & _
                    " LEFT JOIN GenMst gdAct On gdAct.pGenRowID = QRHdr.ActivityId  " & _
                    " WHERE QRHdr.pRowID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "'"
                ' -------------------------------------------------------------------
                DataSet = CommonFxn.GetData(strQry)
                If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Continue For
                dtHdr = DataSet.Tables(0)
                intInspectionMode = Val(dtHdr.Rows(0).Item("InspectionMode"))


                ' -- Load Inspection Report PO Item Details -------------------------
                strQry = "SELECT QRItem.pRowID, QRItem.POItemDtlRowID, QRItem.QRHdrID, QRItem.QRPOItemHdrID, " & _
                    " QRItem.AvailableQty, QRItem.AcceptedQty, " & _
                    " " & _
                    " ISNULL(PO.BuyerPONo,'') + (CASE ISNULL(PO.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(PO.RevisionNumber,'') END) As PONO, " & _
                    " ISNULL(PO.IIPONo,'') As IIPONo, ISNULL(PO.pRowID,'') As POID, PO.POType, " & _
                    " ISNULL(DtlItm.ItemDescr,'') As ItemDescr, ISNULL(Hdr.CustomerItemRef,'') As CustomerItemRef," & _
                    " ISNULL(Hdr.CustomerItemDescr,'') As CustomerItemDescr, ISNULL(Hdr.VendorItemRef,'') As VendorItemRef, " & _
                    " " & IIf(intInspectionMode < 4, "ISNULL(Dtl.OrderQty, 0)", " ISNULL(POTnA.ReqdQty, 0) ") & " As OrderQty, " & _
                    " ISNULL(Dtl.ColorID,'') As ColorID, ISNULL(genClr.MainDescr,'') As ColorDescrDtl, ISNULL(mm.ItemDescr,'') As BaseMatDescr," & _
                    " " & _
                    " ISNULL(QRItem.BaseMaterialID, '') As QRItemBaseMaterialID, ISNULL(QRItemMM.ItemDescr, '') As QRItemBaseMaterialDs, " & _
                    " ISNULL(QRItem.BaseMaterial_AddOnInfo, '') As QRItemBaseMaterial_AddOnInfo, " & _
                    " " & _
                    " ISNULL((Select Top 1 gdSz.SizeGroupDescr From POItemDtlSizeDtl poSz " & _
                    "           Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = poSz.ItemSizeID " & _
                    "           Where poSz.POItemDtlID = Dtl.pRowID And poSz.SetSizeID is null),'') As SizeDescr, " & _
                    " ISNULL(DtlItm.SizeGroupID,'') As ItemSizeGroupID, " & _
                    " ISNULL(DtlItm.ItemNo,'') As ItemNo, ISNULL(DtlItm.ItemBriefDescr,'') As ItemBriefDescr " & _
                    " FROM QRPOItemDtl QRItem " & _
                    " INNER JOIN QRPOItemHdr QRItemHdr On QRItemHdr.pRowID = QRItem.QRPOItemHdrID  " & _
                    " INNER JOIN QRFeedbackHdr QRHdr on QRHdr.pRowID = QRItemHdr.QRHdrID " & _
                    " INNER JOIN POItemDtl Dtl on Dtl.pRowID = QRItem.POItemDtlRowID " & _
                    " INNER JOIN POItemHdr Hdr on Hdr.pRowID = Dtl.PoitemhdrID  " & _
                    " INNER JOIN POHdr PO on PO.pRowID = Hdr.POID  " & _
                    " LEFT JOIN vwMaterialMst QRItemMM On QRItemMM.pRowID = QRItemHdr.BaseMaterialID " & _
                    " LEFT JOIN ItemMst DtlItm On DtlItm.pRowID = Dtl.ItemID " & _
                    " LEFT JOIN POTnA on POTnA.POItemDtlRowID = Dtl.pRowID And POTnA.ActivityID = QRHdr.ActivityID " & _
                    "                               " & IIf(intInspectionMode > 3, "AND ISNULL(QRItemHdr.BaseMaterialID, '') = ISNULL(POTnA.MaterialID,'')", "") & "  " & _
                    " LEFT JOIN vwMaterialMst mm On mm.pRowID = DtlItm.BaseMatID " & _
                    " LEFT JOIN GenMst genClr On genClr.pGenRowID = Dtl.ColorID And genClr.GenID = '010' " & _
                    " WHERE QRItem.QRHdrID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "' " & _
                     " ORDER BY " & IIf(intInspectionMode > 3, " ISNULL(QRItemHdr.BaseMaterialID, ''), ", "") & " " & _
                    "       QRItem.QRPOItemHdrID, QRItem.pRowID "
                ' -------------------------------------------------------------------

                ' -- Load Inspection Intimation Details -----------------------------
                strQry &= "               " & Chr(253) & "                " & _
                    " SELECT pRowID, ISNULL(ID,'') As ID, ISNULL(Name,'') AS Name, EmailID,  " & _
                    " recType, IsLink, IsReport, IsHtmlLink, 1 As IsSelected, 0 As recDirty" & _
                    " FROM QRPOIntimationDetails " & _
                    " WHERE QRHdrID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "' "
                ' -------------------------------------------------------------------

                DataSet = CommonFxn.GetData(strQry)
                If IsNothing(DataSet) OrElse DataSet.Tables.Count < 2 Then Continue For
                dtItemHdr = DataSet.Tables(0)
                dtEmail = DataSet.Tables(1)

                '0~Not Required|2~Intimation Only|6~Vendor Acceptance Required
                intVendorAcceptance = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.VendorAcceptance, Trim(dtHdr.Rows(0).Item("ActivityID")))
                If blnHtmlLinkEnable Then blnHtmlLinkEnable = intVendorAcceptance > 5

                '0~Format1|1~Format2
                intInspectionPrintFormat = FrontObject.ActivityRulesNPolicies(FrontCommon.InspectionRules.InspectionPrintFormat, Trim(dtHdr.Rows(0).Item("ActivityID")))

                iReportFormat = IIf(Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")) = "", intInspectionPrintFormat, Trim(dtHdr.Rows(0).Item("VendorAcceptancePrintFormate")))


                ' Send Mail
                strQry = POFxn.QualityReport_SendIntimationViaMail(dtHdr.Rows(0), dtItemHdr, dtEmail, intVendorAcceptance, iReportFormat, "", False, False, True)
                If Trim(strQry) <> "" Then Continue For 'Error returned from function


                ' -- Update Into QRFeedbackHdr Details ------------------------------
                strQry = "UPDATE QRFeedbackHdr SET " & _
                    " VendorAcceptanceIntimation = getdate(), VendorAcceptancePrintFormate = '" & iReportFormat & "', " & _
                    " VendorAcceptanceOn = NULL, VendorAcceptanceComment = NULL, " & _
                    " VendorAcceptanceHostAddress = NULL, VendorAppectanceByEmail = NULL, " & _
                    " VendorAppectanceByID = NULL, VendorAppectanceByName = NULL " & _
                    " WHERE pRowID = '" & Trim(ds.Tables(0).Rows(i).Item("pRowID")) & "' "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then Continue For
                ' -------------------------------------------------------------------

            Next

        End Sub

#End Region

#Region "Client Side Code"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.MyDashboard,BuyerEaseBH.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/HomePageJS.js'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/JavaScripts.js'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/boxover.js'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/dropdowncontent.js'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            'function ShowModuleList'

            ' ================ Open Form============================================
            sbScript.Append("function ShowModuleList(jModuleID, jModuleDs, jOpenMode)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("   if(jOpenMode > 0)" & vbNewLine)
            sbScript.Append("       window.location = 'ModuleDashboard.aspx?ModuleID='+jModuleID+'&ModduleDs='+jModuleDs+'&param=" & strUserParam & "';  " & vbNewLine)
            sbScript.Append("   else" & vbNewLine)
            sbScript.Append("       window.open('ModuleDashboard.aspx?ModduleID='+jModuleID+'&ModduleDs='+jModuleDs+'&param=" & strUserParam & "')" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '' ======================================================================

            sbScript.Append("function ShowModuleListWithURL(URL)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("   if(URL.includes('&NewWindow=1'))" & vbNewLine)
            sbScript.Append("       window.open(URL.replace('&NewWindow=1',''));  " & vbNewLine)
            sbScript.Append("   else " & vbNewLine)
            sbScript.Append("       window.location = URL;  " & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            '' ================ Report Sub-System Functionality =====================
            sbScript.Append("function ReportSubSystem_OpenReport(repID, RpString, RpMore, RpstrText, RpstrFullTextRight, RowID, OptID) {" & vbNewLine)
            sbScript.Append("   var jRepSel = " & IIf(CommonFxn.User.UserPreferences.Item("ReportSelection") > 0, 1, 0) & ", jURL='';" & vbNewLine)

            sbScript.Append("   switch(repID) {" & vbNewLine)
            sbScript.Append("       case 'MIS071':				// PO Periodic Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS072':				// PO Growth Comparison" & vbNewLine)
            sbScript.Append("       case 'ASSOCIATEPROFILE':				// Associate Profile" & vbNewLine)
            sbScript.Append("           window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/ReportViewer.aspx?rptType=' + repID + '&OptionID='+OptID+'&ParamInfo=' + RpString + '&MoreCriteria=' + RpMore + '&SetText=' + strTrans(strTrans(RpstrText, '#', '%23'), '&', '%26') +'&FullSetText=' + strTrans(strTrans(RpstrFullTextRight, '#', '%23'), '&', '%26') +'&URepID=' + RowID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)

            sbScript.Append("       case 'MIS044':				// PO QA MIS" & vbNewLine)
            sbScript.Append("       case 'MIS054':				// PO Statement" & vbNewLine)
            sbScript.Append("       case 'MIS054PO':			// Vendor PO Statement" & vbNewLine)
            sbScript.Append("       case 'MIS074':				// PO Status Summary" & vbNewLine)
            sbScript.Append("       case 'MIS076':				// Performance Report" & vbNewLine)
            sbScript.Append("       case 'MIS077':				// Delivery Performance - Delay Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS081':              // Order Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS083':				// PO Shipment Summary" & vbNewLine)
            sbScript.Append("       case 'MIS084':				// Bussiness Snapshot" & vbNewLine)
            sbScript.Append("       case 'MIS084A':				// Business Revenue Growth Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS084B':				// On-Time Deliveries Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS084C':				// Claims Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS084D':				// Inspection Summaries" & vbNewLine)
            sbScript.Append("       case 'MIS084E':				// Compliance Status" & vbNewLine)
            sbScript.Append("       case 'MIS085':				// Purchase Order Status" & vbNewLine)
            sbScript.Append("       case 'MIS088':				// PO Periodic Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS055':				// Vendor Performance" & vbNewLine)
            sbScript.Append("       case 'MIS089':				// PO Growth Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS219':				// PO Track Status" & vbNewLine)
            sbScript.Append("       case 'MIS219N':				// PO Pending to Process" & vbNewLine)
            sbScript.Append("       case 'MIS220':				// PO Rejection Count" & vbNewLine)
            sbScript.Append("       case 'MIS230':				// PO Production Planning" & vbNewLine)
            sbScript.Append("       case 'MIS016':				// Vendor (Sample Request) Quotation Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS017':				// Sample Request Statistical Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS018':				// SR Track Status" & vbNewLine)
            sbScript.Append("       case 'MIS018N':				// SR Pending to Process" & vbNewLine)
            sbScript.Append("       case 'MIS020':				// Sample Request Hit Rate" & vbNewLine)
            sbScript.Append("       case 'MIS022':				// Sample Throughput" & vbNewLine)
            sbScript.Append("       case 'MIS021':				// Sample Periodic Comparison" & vbNewLine)
            sbScript.Append("       case 'MIS061':				// Quality Analysis" & vbNewLine)
            sbScript.Append("       case 'MIS062':				// Quality Throughput" & vbNewLine)
            sbScript.Append("       case 'MISItemMst':			// Quality Throughput" & vbNewLine)
            sbScript.Append("       case 'MISASS0':				// Associate Count" & vbNewLine)
            sbScript.Append("       case 'MIS092':				// Payment Ageing" & vbNewLine)
            sbScript.Append("       case 'MIS022C':				// Commission Statement - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS023C':				// Commission Statement - Po Wise" & vbNewLine)
            sbScript.Append("       case 'MIS024C':				// Commission Periodic Comparison - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS025C':				// Commission Periodic Projection - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS070':				// Inspection Planning" & vbNewLine)
            sbScript.Append("       case 'MIS085':				// Customer PO Columnar - MIS" & vbNewLine)
            sbScript.Append("       case 'MIS217ITEM':			// Customer PO Tracking Statement (Item Wise) " & vbNewLine)
            sbScript.Append("       case 'MIS_CashReq':			// Cash Requirement MIS Report " & vbNewLine)
            sbScript.Append("       case 'MIS_MRP27':			// Cash Requirement MIS Report " & vbNewLine)
            sbScript.Append("       case 'MIS172':			    // Technician Work Status " & vbNewLine)
            sbScript.Append("       case 'STK078':				// Stock Ledger" & vbNewLine)
            sbScript.Append("       case 'STK079':				// Stock Ledger - RM" & vbNewLine)
            sbScript.Append("       case 'STK080':				// Location wise Stock in-hand" & vbNewLine)
            sbScript.Append("       case 'STK083':				// Location wise Stock in-hand - RM" & vbNewLine)
            sbScript.Append("       case 'STK081':				// Stock Age Analysis" & vbNewLine)
            sbScript.Append("       case 'STK084':				// Stock Age Analysis - RM" & vbNewLine)
            sbScript.Append("       case 'Ven011':				// Style Master Listing - 2 " & vbNewLine)
            sbScript.Append("       case 'MIS_CASHFLOWCOMP':	// Cash Flow for Company  " & vbNewLine)
            sbScript.Append("       case 'MIS_CASHFLOWAGENT':	// Cash Flow for Agent  " & vbNewLine)
            sbScript.Append("       case 'MIS026C':				// Commission Reciept Priodic compersion  " & vbNewLine)
            sbScript.Append("       case 'COSTSHEET':			// Cast Sheet " & vbNewLine)
            sbScript.Append("       case 'MIS_TaskToDo':		// Task To Do Advance " & vbNewLine)
            sbScript.Append("       case 'STK090':	            // Stock Material Tracking  " & vbNewLine)
            sbScript.Append("       case 'MIS_MRP27':	            // MRP Profitability Report  " & vbNewLine)
            sbScript.Append("       case 'MIS_WIP':	            // WIP " & vbNewLine)
            sbScript.Append("           jURL = '" + CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "' +  ((jRepSel>0) ? '/Helps/SelectionCriteria.aspx' : '/Reports/Specialdttohtml.aspx');" & vbNewLine)
            sbScript.Append("           window.open(jURL + '?ParamInfo=' + repID + '&OptionID='+OptID+'&setDefValue=' + RpString + '&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=' + RpMore + '&SetText=' + strTrans(strTrans(RpstrText, '#', '%23'), '&', '%26') +'&FullSetText=' + strTrans(strTrans(RpstrFullTextRight, '#', '%23'), '&', '%26') +'&URepID=' + RowID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)

            sbScript.Append("       case 'PM001':				// PM Tracker" & vbNewLine)
            '' sbScript.Append("           parent.location = '../PMTracker/PMTrackerList.aspx?ParamInfo=" & strRepID & "&OptionID=" & strOptionID & "&CommunityID=" & strCommunityID & "&setDefValue='+strParamString+'&SetText='+strText+'&FullSetText='+strFullTextRight+'&SearchID=&SearchText=<%=strSearchText%>&MoreCriteria=<%=strMoreCriteria%>&NavSearch=&EntryMode=2';" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)

            sbScript.Append("       default:" & vbNewLine)
            sbScript.Append("       jURL = '" + CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "' + ((jRepSel>0) ? " & "'/Helps/SelectionCriteria.aspx' : '/Reports/DtToHtml.aspx');" & vbNewLine)
            sbScript.Append("       window.open(jURL + '?ParamInfo=' + repID + '&OptionID='+OptID+'&setDefValue=' + RpString + '&SetText=&SearchID=&SearchText=&SearchGo=&MoreCriteria=' + RpMore + '&SetText=' + strTrans(strTrans(RpstrText, '#', '%23'), '&', '%26') +'&FullSetText=' + strTrans(strTrans(RpstrFullTextRight, '#', '%23'), '&', '%26') +'&URepID=' + RowID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("   } // switch " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '// ======================================================================

            '' ================ Tree Functionality ===================================
            'Function ConfigAttentions
            sbScript.Append("function ConfigAttentions(jFormID,jContentID,jUserID) {" & vbNewLine)
            sbScript.Append("   SetValueByID('hdReLoadCSParam','',jContentID+'|0');" & vbNewLine)
            sbScript.Append("   jsC1Window_Show(jRootPath + '/Helps/FormConfigAttentions.aspx?FormID='+jFormID+'&UserID='+jUserID+'&PostActionButton=btnReLoadCS', 'Attention Configuration...', 1, false, false, 800, 600);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            ''function ConfigQACS
            sbScript.Append("function ConfigQACS(jContentID) {" & vbNewLine)
            sbScript.Append("   SetValueByID('hdReLoadCSParam','',jContentID+'|0');" & vbNewLine)
            sbScript.Append("   jsC1Window_Show(jRootPath + '/Helps/FormConfigShuffleDetail.aspx?FormID=" & strFormID & "&ContentID='+jContentID+'&PostActionButton=btnReLoadCS', 'Filter Configuration...', 1, false, false, 600, 400);" & vbNewLine)
            'sbScript.Append("   var jRefresh = window.showModalDialog(jRootPath+'/Helps/FormConfigShuffleDetail.aspx?FormID=" & strFormID & "&ContentID='+jContentID+'','windShuffleFormContent','dialogWidth:40;dialogHeight:34; edge: Sunken; center: Yes; resizable: Yes; status: Yes;');" & vbNewLine)
            'sbScript.Append("   if(jRefresh == null || !jRefresh) return;  " & vbNewLine)
            'sbScript.Append("   LoadCS(jContentID,0);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            'Function ConfigRepCS'
            sbScript.Append("function ConfigRepCS(jContentID) { " & vbNewLine)
            sbScript.Append("   SetValueByID('hdReLoadCSParam','',jContentID+'|0');" & vbNewLine)
            sbScript.Append("   jsC1Window_Show(jRootPath + '/Helps/FormConfigReportSelection.aspx?FormID=" & strFormID & "&ContentID='+jContentID+'&PostActionButton=btnReLoadCS', 'Advance Filter...', 1, false, false, 600, 500);" & vbNewLine)
            'sbScript.Append("   var jRefresh;" & vbNewLine)
            'sbScript.Append("   while (1)" & vbNewLine)
            'sbScript.Append("   {" & vbNewLine)
            'sbScript.Append("       jRefresh = window.showModalDialog(jRootPath+'/Helps/FormConfigReportSelection.aspx?FormID=" & strFormID & "&ContentID='+jContentID+'','windShuffleFormContent','dialogWidth:36;dialogHeight:22; edge: Sunken; center: Yes; resizable: Yes; status: Yes;');" & vbNewLine)
            'sbScript.Append("       if(jRefresh == null || !jRefresh) " & vbNewLine)
            'sbScript.Append("       return;" & vbNewLine)
            'sbScript.Append("           if(jRefresh == 1)" & vbNewLine)
            'sbScript.Append("           {" & vbNewLine)
            'sbScript.Append("               LoadCS(jContentID,0);" & vbNewLine)
            'sbScript.Append("           }" & vbNewLine)
            'sbScript.Append("       jRefresh = window.showModalDialog(jRootPath+'/Helps/FormConfigShuffleDetail.aspx?FormID=" & strFormID & "&ContentID='+jContentID+'','windShuffleFormContent','dialogWidth:30;dialogHeight:24; edge: Sunken; center: Yes; resizable: Yes; status: Yes;');" & vbNewLine)
            'sbScript.Append("   } " & vbNewLine)
            sbScript.Append("  }" & vbNewLine)

            'Function LoadCS'
            sbScript.Append("function ReLoadCS() {" & vbNewLine)
            sbScript.Append("   var sVal, arr, iForceReload = 0;" & vbNewLine)
            sbScript.Append("   sVal = GetValueByID('hdReLoadCSParam');" & vbNewLine)
            sbScript.Append("   arr = sVal.split('|');" & vbNewLine)
            sbScript.Append("   sVal = allTrim(arr[0]);" & vbNewLine)
            sbScript.Append("   if(IsBlank(sVal)) return;" & vbNewLine)
            sbScript.Append("   if(arr.length > 1) iForceReload = getInteger(arr[1]);" & vbNewLine)
            sbScript.Append("   if(sVal == 'CS')" & vbNewLine)
            sbScript.Append("   { window.location.reload(); return;}" & vbNewLine)
            sbScript.Append("   LoadCS(sVal,iForceReload)" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            'Function LoadCS'
            sbScript.Append("function LoadCS(jContentID,iForceReload)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("   var objCSInfo='', objLoaded;   " & vbNewLine)
            sbScript.Append("   objCSInfo = eval('document.all.exInfo' +jContentID+ '');" & vbNewLine)
            sbScript.Append("   objLoaded = eval('document.all.hdLoaded' +jContentID+ '');" & vbNewLine)
            sbScript.Append("   if(objCSInfo == null) " & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   if(objLoaded != null) " & vbNewLine)
            sbScript.Append("    {" & vbNewLine)
            sbScript.Append("       if(objLoaded.value < 0) " & vbNewLine)
            sbScript.Append("           return;" & vbNewLine)
            sbScript.Append("           objLoaded.value = -1;" & vbNewLine)
            sbScript.Append("    }" & vbNewLine)
            sbScript.Append("     // Show Repeater" & vbNewLine)
            sbScript.Append("       objCSInfo.innerHTML = " & Chr(34) & "<br class='FourPX' />&nbsp;&nbsp;&nbsp;" & Chr(34) & "" & vbNewLine)
            sbScript.Append("       +" & Chr(34) & "<img alt='Loading' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/loading.gif' />" & Chr(34) & "" & vbNewLine)
            sbScript.Append("       +" & Chr(34) & "&nbsp;Loading...<br /><br class='FourPX' />" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("       setTimeout('LoadViaAjax(" & Chr(34) & "'+jContentID+'" & Chr(34) & ",'+iForceReload+')',250);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            'Function LoadViaAjax'
            sbScript.Append("function LoadViaAjax(jContentID,jForceReload)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("   var str, objLoaded, objCSInfo;" & vbNewLine)
            sbScript.Append("   //objLoaded = eval('document.Form1.hdLoaded' +jContentID+ '');" & vbNewLine)
            sbScript.Append("   objLoaded=eval(GetValueObj('hdLoaded' +jContentID+ ''));" & vbNewLine)
            sbScript.Append("   objCSInfo = eval('document.all.exInfo' +jContentID+ '');" & vbNewLine)
            sbScript.Append("   if(objCSInfo == null) " & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   // ----- Get Content ---------------------------" & vbNewLine)
            sbScript.Append("   str = MyDashboard.LoadPanelContentViaAJAX('" & strFormID & "', jContentID, jForceReload).value;" & vbNewLine)
            sbScript.Append("   if(str == null) return;" & vbNewLine)

            sbScript.Append("   objCSInfo.innerHTML = str;" & vbNewLine)
            sbScript.Append("   objLoaded=eval(GetValueObj('hdLoaded' +jContentID+ ''));" & vbNewLine)
            sbScript.Append("   if(objLoaded != null)" & vbNewLine)
            sbScript.Append("       objLoaded.value = 1;" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            'Function ShowCSTree'
            sbScript.Append("function ShowCSTree(jContentID)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("   var IsShow, objEx, objLoaded;" & vbNewLine)
            sbScript.Append("   ShowTree(jContentID);" & vbNewLine)
            sbScript.Append("   objEx = eval('document.all.ex' +jContentID+ '');" & vbNewLine)
            sbScript.Append("   IsShow = GetDisplayStyle(objEx);" & vbNewLine)
            sbScript.Append("   if(!IsShow) " & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   objLoaded = eval('document.all.hdLoaded' +jContentID+ '');" & vbNewLine)
            sbScript.Append("   if(objLoaded != null && getInteger(objLoaded.value) == 0) " & vbNewLine)
            sbScript.Append("   LoadCS(jContentID,0);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            '=================== Center Spread - Support Function ==================='
            'function ResetQAConfig'
            sbScript.Append(" function ResetQAConfig(jContentID)" & vbNewLine)
            sbScript.Append("  {" & vbNewLine)
            sbScript.Append("    jRtnVal =  MyDashboard.ResetQuickAccessSelectionSetting('" & strFormID & "', jContentID).value;" & vbNewLine)
            sbScript.Append("    if(IsBlank(jRtnVal))" & vbNewLine)
            sbScript.Append("    { " & vbNewLine)
            sbScript.Append("        alert('Could not reset settings.');" & vbNewLine)
            sbScript.Append("        return; " & vbNewLine)
            sbScript.Append("    } " & vbNewLine)
            sbScript.Append("    LoadCS(jContentID,0);" & vbNewLine)
            sbScript.Append("  }" & vbNewLine)


            'Function jsContentPageLoad
            sbScript.Append("function jsContentPageLoad()" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)

            ' Show payment outstanding message in alert box to admin only
            If CommonFxn.GetValidationValue(100) = 1 AndAlso CommonFxn.User.IsAdmin AndAlso Trim(CommonFxn.PErrorMessage) <> "" Then
                sbScript.Append(" alert('" & Trim(Replace(Replace(CommonFxn.PErrorMessage, Chr(10), ""), Chr(13), "\n")) & "');" & vbNewLine)
            End If

            sbScript.Append("   InitJS('" & strFormID & "',MyDashboard,'" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            sbScript.Append("   SetServerDate(" & Chr(34) & (Now.Date.Year) & Chr(34) & "," & Chr(34) & (Now.Date.Month - 1) & Chr(34) & "," & Chr(34) & Format(Now, "dd,HH,mm,ss") & Chr(34) & ");" & vbNewLine)
            sbScript.Append("   TimeTicker();" & vbNewLine)
            sbScript.Append("   document.all.imgVerticalLimits.height = screen.availHeight - 300;" & vbNewLine)

            If CommonFxn.User.LoggedIn And CommonFxn.User.UserPreferences.Item("PasswordExpired") = 1 Then
                sbScript.Append("LoadLink(4," & Chr(34) & CommonFxn.User.ID & Chr(34) & ");" & vbNewLine)
            End If
            sbScript.Append("   PreLoadCS();" & vbNewLine)

            If CommonFxn.User.LoggedIn AndAlso CommonFxn.User.IsAdmin AndAlso blnSync AndAlso CommonFxn.GetValidationValue(81) = 1 Then
                sbScript.Append("   MyDashboard.SendIntimation();" & vbNewLine)
            End If

            sbScript.Append(" }" & vbNewLine)


            'Function QuickAccessView
            sbScript.Append("function QuickAccessView(jContentID) { " & vbNewLine)
            sbScript.Append("   var i, strSave='', jRtnVal, hdObjID, hdObjType, hdObjVal, hdObjVal1, hdObjVal2, hdObjVal3;" & vbNewLine)
            sbScript.Append("   hdObjID   = GetValueObj('hdObjID' + jContentID + '');" & vbNewLine)
            sbScript.Append("   hdObjType = GetValueObj('hdObjType' + jContentID + ''); " & vbNewLine)
            sbScript.Append("   hdObjVal  = GetValueObj('hdObjVal' + jContentID + ''); " & vbNewLine)
            sbScript.Append("   hdObjVal1 = GetValueObj('hdObjVal1' + jContentID + ''); " & vbNewLine)
            sbScript.Append("   hdObjVal2 = GetValueObj('hdObjVal2' + jContentID + ''); " & vbNewLine)
            sbScript.Append("   hdObjVal3 = GetValueObj('hdObjVal3' + jContentID + ''); " & vbNewLine)
            sbScript.Append("   if(hdObjID == null) return true;" & vbNewLine)

            'sbScript.Append("   alert(hdObjID.length +'\n'+ hdObjType.length +'\n'+ hdObjVal.length +'\n'+ hdObjVal1.length +'\n'+ hdObjVal2.length +'\n'+ hdObjVal3.length);" & vbNewLine)
            'sbScript.Append("   return true;" & vbNewLine)

            sbScript.Append("   if (hdObjID.length == null) {" & vbNewLine)
            sbScript.Append("               strSave = hdObjID.value + '~'+ hdObjType.value +'~'+ hdObjVal.value " & vbNewLine)
            sbScript.Append("                   +'~'+ hdObjVal1.value +'~'+ hdObjVal2.value +'~'+ hdObjVal3.value;" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("       else { " & vbNewLine)
            sbScript.Append("               for(i=0; i<hdObjID.length ; i++) { " & vbNewLine)
            sbScript.Append("                   strSave += ( IsBlank(strSave) ? '' : '|') " & vbNewLine)
            sbScript.Append("                       + hdObjID[i].value + '~'+ hdObjType[i].value +'~'+ hdObjVal[i].value " & vbNewLine)
            sbScript.Append("                       +'~'+ hdObjVal1[i].value +'~'+ hdObjVal2[i].value +'~'+ hdObjVal3[i].value;" & vbNewLine)
            sbScript.Append("               } // for" & vbNewLine)
            sbScript.Append("    }" & vbNewLine)

            sbScript.Append("   jRtnVal =  MyDashboard.SaveQuickAccessSelectionSetting('" & strFormID & "', jContentID, strSave).value;" & vbNewLine)
            sbScript.Append("   if(IsBlank(jRtnVal)) return;" & vbNewLine)

            sbScript.Append("   // --- Navigate to URL ----------------------------------" & vbNewLine)
            sbScript.Append("   var arr = jRtnVal.split('" & Chr(253) & "');" & vbNewLine)
            sbScript.Append("   OpenFormParam(arr[0],getInteger(arr[1]),arr[2],arr[3],arr[4]);" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            '================ Exceptions =========================================='
            sbScript.Append("function OpenException(jExceptionType, jExceptionID, jExceptionDescr, jActTypeID, jSubActID, jSubActDs, jExceptionRole)" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            sbScript.Append("   var jValue = '', jSetDefVal='', jSetText=''; " & vbNewLine)
            sbScript.Append("   if (parseInt(jExceptionType) < 50) {" & vbNewLine)
            sbScript.Append("       switch (jExceptionType)" & vbNewLine)
            sbScript.Append("       {" & vbNewLine)
            sbScript.Append("           case '045' :            // PO Alerts & Exceptions" & vbNewLine)
            sbScript.Append("			    jSetDefVal = '012' + jExceptionType + '||||||||||||||||||||||||||'" & vbNewLine)
            sbScript.Append("               + jExceptionRole + '" & Replace(Space(35), " ", "|") & "' + '1|' + '" & Replace(Space(41), " ", "|") & "' + jExceptionID " & vbNewLine)
            sbScript.Append("               + '||'+ jActTypeID +'~'+ jSubActID + '||||';" & vbNewLine)
            sbScript.Append("               jSetText = '" & Replace(Space(22), " ", "|") & "'  + jExceptionDescr + '||' + jSubActDs + '|'; " & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)
            sbScript.Append("           case '047' :            // SR Alerts & Exceptions" & vbNewLine)
            sbScript.Append("               jSetDefVal = '012' + jExceptionType + '||||||||||||||||||||||||||'" & vbNewLine)
            sbScript.Append("               + jExceptionRole + '" & Replace(Space(35), " ", "|") & "' + '1|' + '" & Replace(Space(34), " ", "|") & "' + jExceptionID " & vbNewLine)
            sbScript.Append("               + '||'+ jActTypeID +'~'+ jSubActID + '||||';" & vbNewLine)
            sbScript.Append("               jSetText = '" & Replace(Space(15), " ", "|") & "' + jExceptionDescr + '||' + jSubActDs + '|';" & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)
            sbScript.Append("           case '048' :            // Task to-do" & vbNewLine)

            sbScript.Append("               break; " & vbNewLine)
            sbScript.Append("           default : " & vbNewLine)
            sbScript.Append("               return; " & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       jValue = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/DtToHtml.aspx'" & vbNewLine)
            sbScript.Append("	    + '?ParamInfo=012' + jExceptionType + '' " & vbNewLine)
            sbScript.Append("       + '&OptionID=301016000'" & vbNewLine)
            sbScript.Append("       + '&MoreCriteria='" & vbNewLine)
            sbScript.Append("       + '&setDefValue=' + jSetDefVal + ''" & vbNewLine)
            sbScript.Append("       + '&SetText=' + jSetText + ''" & vbNewLine)
            sbScript.Append("       + '&SearchID=hdParam&SearchText=hdParamText&SkipSelSetting=1';" & vbNewLine)
            sbScript.Append("       window.open(jValue,'_blank',''); " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {   " & vbNewLine)
            sbScript.Append("       switch (jExceptionID.trim()) {" & vbNewLine)
            sbScript.Append("           case '000000001':            // Stock Min Level FG" & vbNewLine)
            sbScript.Append("               jValue = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx'" & vbNewLine)
            sbScript.Append("	            + '?ParamInfo=STK086'" & vbNewLine)
            sbScript.Append("	            + '&OptionID=302086000';" & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)
            sbScript.Append("           case '000000002':            // Stock Min Level FG" & vbNewLine)
            sbScript.Append("               jValue = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx'" & vbNewLine)
            sbScript.Append("	            + '?ParamInfo=STK088'" & vbNewLine)
            sbScript.Append("	            + '&OptionID=302088000'; " & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)
            sbScript.Append("           case '000000003':            // Stock Min Level FG " & vbNewLine)
            sbScript.Append("               jValue = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx'" & vbNewLine)
            sbScript.Append("	            + '?ParamInfo=STK087'" & vbNewLine)
            sbScript.Append("	            + '&OptionID=302087000'; " & vbNewLine)
            sbScript.Append("               break;" & vbNewLine)
            sbScript.Append("           case '000000004':            // Stock Min Level FG" & vbNewLine)
            sbScript.Append("               jValue = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/SpecialDtToHTML.aspx'" & vbNewLine)
            sbScript.Append("	            + '?ParamInfo=STK089'" & vbNewLine)
            sbScript.Append("	            + '&OptionID=302089000';" & vbNewLine)
            sbScript.Append("               break; " & vbNewLine)
            sbScript.Append("           case '000000005':            // Enquiry FollowUp" & vbNewLine)
            sbScript.Append("               jSetDefVal = 'EnqL||' + GetSystemDateV5(1) + '|'+jsDateAdd('',2,2,1)+'|||||||||||||||||||||3|99||' + jExceptionRole + '||||||||||||||||||||||||||||||||||0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|0|||||||'; jSetText = '||||';" & vbNewLine)
            sbScript.Append("               jValue = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/DtToHtml.aspx'" & vbNewLine)
            sbScript.Append("	            + '?ParamInfo=EnqL' " & vbNewLine)
            sbScript.Append("               + '&OptionID=301027000'" & vbNewLine)
            sbScript.Append("               + '&MoreCriteria='" & vbNewLine)
            sbScript.Append("               + '&setDefValue=' + jSetDefVal + ''" & vbNewLine)
            sbScript.Append("               + '&SetText=' + jSetText + ''" & vbNewLine)
            sbScript.Append("               + '&SearchID=hdParam&SearchText=hdParamText&SkipSelSetting=1';" & vbNewLine)
            sbScript.Append("               break; " & vbNewLine)
            sbScript.Append("           default:" & vbNewLine)
            sbScript.Append("               return;" & vbNewLine)
            sbScript.Append("       } " & vbNewLine)
            sbScript.Append("       window.open(jValue,'_blank',''); " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            '=============== End = Exceptions ====================================='

            '=================== Statistics ======================================='
            sbScript.Append("function OpenStatistics(jCallFrom)" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("    jValue = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/Statistics.aspx' " & vbNewLine)
            sbScript.Append("    + '?StatisticsID=' + ( (jCallFrom==1) ? 'PO' : 'SC' ) + ''" & vbNewLine)
            sbScript.Append("    + '&OptionID=' + ( (jCallFrom==1) ? '301015000' : '301004000' ) " & vbNewLine)
            sbScript.Append("    + '&CellData=' + ( (jCallFrom==1 && GetValue('cboPOStatValue') != null) ? GetValue('cboPOStatValue') : '1' ) " & vbNewLine)
            sbScript.Append("    + '&CommunityID=&LevelID=0';" & vbNewLine)
            sbScript.Append("    window.open(jValue,'_blank','');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            '=============== End = Statistics ====================================='

            ' =================== Page Load ========================================'
            'Function SetShortcuts'
            sbScript.Append("function SetShortcuts()" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            sbScript.Append("   window.open('Master/UserMaster/ShortcutMenu.aspx?OptionID=301086000&Mode=&UserID=" & Trim(CommonFxn.User.ID) & "&OpenMode=0','_blank','');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)

            'Function PreLoadCS
            sbScript.Append("function PreLoadCS()" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            Dim intCSLoop1 As Integer
            drPreCS = dtFormConfig.Select("IsApplicable > 0 And ShowNoShow = 2")
            For intCSLoop1 = 0 To drPreCS.Length - 1
                sbScript.Append("LoadCS('" & Trim(drPreCS(intCSLoop1).Item("ContentID")) & "',0);" & vbNewLine)
            Next
            sbScript.Append("}" & vbNewLine)

            ' ---- Log ME Out ------------------------------------------------------
            sbScript.Append("function jsLogMeOut() { " & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & ancLogout.ClientID & "', '', 'click','');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append("function UserDetailSelection()" & vbNewLine)
            sbScript.Append("{   " & vbNewLine)
            'sbScript.Append(" SetValueByID('divLogOut_Table','html','" & FrontObject.FixJSText(FrontObject.GetUserDetailSection()) & "');  " & vbNewLine)
            sbScript.Append("   dropdowncontent.init('lnkLogout', 'left-bottom', 500, 'mouseover');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" UserDetailSelection(); " & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)
            'Registering Script with Script Manager'
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

#Region "Vendor Can be View Only"
        Public Sub Vendorfunction(strUserParam As String)


            Dim intLoop As Integer
            Dim strQry, strFirstParentID As String
            Dim ds As DataSet
            Dim dr As DataRow

            ' ------ Load an Empty Data Table -----------------------------------------
            strQry = "Select 0 As id, 0 As Parent_ID, Space(255) As Title, " & _
                " Space(255) As URL, Space(255) As Image, 0 As Sequence Where 1=2 "
            ' -------------------------------------------------------------------------
            ' ------ Load Menu Data ---------------------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select mnu.MenuID, mnu.OptionName, '' As ParentID, '' As OptionID, '' As FormName, 1 As OpenMode " & _
                " From sysMenu mnu " & _
                " Where mnu.ParentID = '' And mnu.MenuID " & _
                " 	in (Select mnu1.ParentID From sysMenu mnu1 " & _
                " 		Inner Join OptionTable opt on opt.OptionID = mnu1.OptionID " & _
                "       Where Opt.Applicability in ('L', 'M', 'R') " & _
                "               And mnu1.ParentID = mnu.MenuID And Substring(mnu1.OptionID,1,6) " & _
                " 			        in (Select Substring(ur.OptionID,1,6) From UserRight ur " & _
                " 				        Where ur.UserID = '" & CommonFxn.User.ID & "' " & _
                "	                        And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ",'401015000','401101000','301060000','402070000') ") & " " & _
                "                           And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                "                           And Substring(ur.OptionID,1,6) = Substring(mnu1.OptionID,1,6)) ) " & _
                " UNION                     " & _
                " Select mnu.MenuID, mnu.OptionName, mnu.ParentID, mnu.OptionID, opt.FormName, opt.OpenMode " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Where Opt.Applicability in ('L', 'M', 'R') " & _
                "       And Substring(mnu.OptionID,1,6) " & _
                " 	        in (Select Substring(ur.OptionID,1,6) From UserRight ur " & _
                " 		            Where UserID = '" & CommonFxn.User.ID & "' " & _
                "	                        And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ",'401015000','401101000','301060000','402070000') ") & " " & _
                "                           And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                "                           And Substring(ur.OptionID,1,6) = Substring(mnu.OptionID,1,6)) " & _
                " ORDER BY ParentID, MenuID "
            ' -------------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)

            ' ------ Populate Menu Data -----------------------------------------------
            strFirstParentID = ""
            For intLoop = 0 To ds.Tables(1).Rows.Count - 1
                dr = ds.Tables(0).NewRow()
                dr("ID") = ds.Tables(1).Rows(intLoop).Item("MenuID")
                dr("Title") = IIf(Trim(ds.Tables(1).Rows(intLoop).Item("FormName")) <> "", Chr(187) & "&nbsp;", "") _
                    & "&nbsp;" & ds.Tables(1).Rows(intLoop).Item("OptionName") & "&nbsp;&nbsp;&nbsp;"
                ' dr("URL") = "javascript:LoadLink(92, '" & Replace(ds.Tables(1).Rows(intLoop).Item("FormName"), "'", "&#39;") & "'," & ds.Tables(1).Rows(intLoop).Item("OpenMode") & ",'" & Replace(UserParam, "'", "&#39;") & "')"
                dr("URL") = "javascript:OpenFormParam('" & Replace(ds.Tables(1).Rows(intLoop).Item("FormName"), "'", "&#39;") & "'," & ds.Tables(1).Rows(intLoop).Item("OpenMode") & ",'" & Replace(strUserParam, "'", "&#39;") & "', '" & Replace(ds.Tables(1).Rows(intLoop).Item("OptionID"), "'", "&#39;") & "')"
                dr("Image") = ""    ' IIf(Trim(ds.Tables(1).Rows(intLoop).Item("FormName")) <> "", "dblarrow.gif", "")
                dr("Sequence") = intLoop + 1
                dr("Parent_id") = IIf(Trim(ds.Tables(1).Rows(intLoop).Item("ParentID")) = "", DBNull.Value, Trim(ds.Tables(1).Rows(intLoop).Item("ParentID")))
                ds.Tables(0).Rows.Add(dr)
                If Trim(strFirstParentID) = "" And Trim(ds.Tables(1).Rows(intLoop).Item("ParentID")) <> "" Then strFirstParentID = Trim(ds.Tables(1).Rows(intLoop).Item("ParentID"))
            Next
            '' -------------------------------------------------------------------------

            ' ------ Add My Profile Option --------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = "901098000"
            dr("Title") = Chr(187) & "&nbsp;&nbsp;My Profile&nbsp;&nbsp;&nbsp;"
            dr("URL") = "javascript:LoadLink(3, '" & CommonFxn.User.ID & "')"
            dr("Image") = ""    ' "dblarrow.gif"
            dr("Sequence") = intLoop + 1
            dr("Parent_id") = IIf(Trim(strFirstParentID) = "", DBNull.Value, Trim(strFirstParentID))
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1
            '' -------------------------------------------------------------------------

            '' ------ Add Change Password ----------------------------------------------
            dr = ds.Tables(0).NewRow()
            dr("ID") = "901099000"
            dr("Title") = Chr(187) & "&nbsp;&nbsp;Change Password&nbsp;&nbsp;&nbsp;"

            dr("URL") = "javascript:LoadLink(4, '" & CommonFxn.User.ID & "')"
            dr("Image") = ""    ' "dblarrow.gif"
            dr("Sequence") = intLoop + 1
            dr("Parent_id") = IIf(Trim(strFirstParentID) = "", DBNull.Value, Trim(strFirstParentID))
            ds.Tables(0).Rows.Add(dr)
            intLoop += 1

            dtvendor = ds.Tables(1)

            ' ===== Center Spread ==========================================

            Response.Write("<table width='100%' border='1px solid black;'>")
            Response.Write("<tr>")
            Response.Write("<td width='50%'>")
            ' ----- Left Panel  -----------------
            Response.Write("<table border='0'>")
            '-------Customer Can be View Only------------
            'Response.Write("<tr>")
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px;'>")
            Response.Write("<b><center>Vendor View Only</center></b>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '------Sample Module-------------
            Response.Write("<div>")
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>1- Sample Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")

            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301006000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401048000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402095000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402093000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402021000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "301061000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401043000" Then

                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("VENDORVIEW") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                Next
            End If
            '------PO Module-------------
            Response.Write("<div>")
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>2- PO Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")
            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    'CUSTOMER
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301015000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401029000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "301016000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401063000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401034000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401039000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401063000" Then
                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("VENDORVIEW") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                    ''VENDOR
                    'If ds.Tables(1).Rows(intLoop1)("OptionId") = "302015000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "302016000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "302071000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "302074000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "302073000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "302072000" Then
                    '    Dim strURLVendorView As String
                    '    strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                    '                                        & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                    '                                        & Chr(34) & Trim("VENDORVIEW") & Chr(34) & ", " _
                    '                                        & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                    '    Response.Write("<tr>")
                    '    Response.Write("<td><li style='margin-left: 3px;'>")
                    '    Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                    '    Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                    '    Response.Write("</a>&nbsp;</td> </li>")
                    '    Response.Write("</tr>")

                    'End If
                Next
            End If
            '------Quality Module-------------

            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>3- Quality Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")
            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301021000" Then
                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("VENDORVIEW") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                Next
            End If

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param=VENDORVIEW&Status=Close&OpenMode=0'"">PO on which Inspection is already done</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param=VENDORVIEW&Status=MAKEAPLAN&OpenMode=0'"">PO on which inspection is pending</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param=VENDORVIEW&Status=PENDINGFORAPPROVAL&OpenMode=0'"">PO on which inspection done</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param=VENDORVIEW&Status=INTIMATIONSENT&OpenMode=0'"">PO on which inspection is approved by Buying House</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param=VENDORVIEW&Status=INTIMATIONACCEPTED&OpenMode=0'"">PO on which Inspection approved by Customer</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param=VENDORVIEW&Status=INTIMATIONACCEPTEDVENDOR&OpenMode=0'"">Pending inspection for approval from Customer/Buying House with Ageing</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")
            '------Logistics Module-------------
            Response.Write("<div>")
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>4- Logistics Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")


            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceAddEntry.aspx?OptionID=301031000&POItemHdrID='"">PO on which Final Inspection is done but Invoice not generated</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301060000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402070000" Then
                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("VENDORVIEW") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                Next
            End If

            '------Logistics Module-------------
            Response.Write("</table>")
            ' ----- Left Panel - Quick Link & File Cabinet -----------------
            Response.Write("</td>")
            Response.Write("<td>")
            ' ----- Right Panel-----------------
            'Customer
            Response.Write("<table border='0'>")
            '-------Customer Can be View Only------------
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px;'>")
            Response.Write("<b><center>Vendor Can Work and View</center></b>")
            Response.Write("</td>")
            Response.Write("</tr>")
            '------Sample Module-------------
            Response.Write("<div>")
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>1- Sample Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")

            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301006000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402028000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402095000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402093000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402021000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "301061000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401043000" Then
                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                Next
            End If
            '------PO Module-------------
            Response.Write("<div>")
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>2- Vendor PO Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")
            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301015000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401029000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "301016000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401063000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401034000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "401039000" Then
                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                Next
            End If
            '------Quality Module-------------

            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>3- Quality Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")
            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301021000" Then
                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                Next
            End If

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param&Status=Close&OpenMode=0'"">PO on which Inspection is already done</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param&Status=MAKEAPLAN&OpenMode=0'"">PO on which inspection is pending</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param&Status=PENDINGFORAPPROVAL&OpenMode=0'"">PO on which inspection done</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param&Status=INTIMATIONSENT&OpenMode=0'"">PO on which inspection is approved by Buying House</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param&Status=INTIMATIONACCEPTED&OpenMode=0'"">PO on which Inspection approved by Customer</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?OptionID=401042000&ParamInfo=120&param&Status=INTIMATIONACCEPTEDVENDOR&OpenMode=0'"">Pending inspection for approval from Customer/Buying House with Ageing</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")
            '------Logistics Module-------------
            Response.Write("<div>")
            Response.Write("<tr>")
            Response.Write("<td style='font-size: 12px; border-top: 1px solid black; width: 484px;'>")
            Response.Write("<b>4- Logistics Module</b>")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td><li style='margin-left: 3px;'>")
            Response.Write("<span style='text-decoration: none;margin-left: 3px;'><a  class='AncHomePage' href='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Shipping/InvoiceAddEntry.aspx?OptionID=301031000&POItemHdrID='"">PO on which Final Inspection is done but Invoice not generated</a></span>")
            Response.Write("</td> </li>")
            Response.Write("</tr>")

            If ds.Tables(1).Rows.Count > 0 Then
                For intLoop1 = 0 To ds.Tables(1).Rows.Count - 1
                    If ds.Tables(1).Rows(intLoop1)("OptionId") = "301060000" Or ds.Tables(1).Rows(intLoop1)("OptionId") = "402070000" Then
                        Dim strURLVendorView As String
                        strURLVendorView = "javascript:OpenFormParam(" & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("FormName")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OpenMode")) & Chr(34) & ", " _
                                                            & Chr(34) & Trim("VENDORVIEW") & Chr(34) & ", " _
                                                            & Chr(34) & Trim(ds.Tables(1).Rows(intLoop1).Item("OptionID")) & Chr(34) & ")"
                        Response.Write("<tr>")
                        Response.Write("<td><li style='margin-left: 3px;'>")
                        Response.Write("&nbsp;<a class='AncHomePage' href='" & strURLVendorView & "'>")
                        Response.Write(ds.Tables(1).Rows(intLoop1).Item("OptionName"))
                        Response.Write("</a>&nbsp;</td> </li>")
                        Response.Write("</tr>")

                    End If
                Next
            End If
            '------Logistics Module-------------
            Response.Write("</table>")
            'Customer
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub

#End Region

    End Class
End Namespace

