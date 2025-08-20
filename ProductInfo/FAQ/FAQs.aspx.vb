Namespace BuyerEaseBH

    Partial Class FAQs
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon


        Public Dataset As New Dataset
        Public dtDtl As New DataTable

        Public strOptionID, strPageName As String
        Public intOpenMode, intPageType As Integer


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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strOptionID = Request("OptionID")
            intOpenMode = Val(Request("OpenMode"))
            intPageType = Val(Request("PageType"))

            If Not Page.IsPostBack Then btnSearchGo_ServerClick(sender, e)
            Me.Title = strPageName
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            Select Case intPageType
                Case 51             ' 51 - FAQs
                    strPageName = "Frequently Asked Questions"
                    LoadFAQ()
                Case 52             ' 53 - Downloads
                    strPageName = "Downloads"
                    LoadDownloads()
                Case Else           ' 43 - Technical Features; 44 - Why to Join
                    If intPageType <> 43 Then intPageType = 44
                    strPageName = IIf(intPageType = 43, "Technical Features", "Why to Join?")
                    LoadSysData()
            End Select

            If intPageType = 43 Or intPageType = 44 Then

            Else
            End If
        End Sub
#Region " Load Data "
        Private Sub LoadFAQ()
            Dim strSql As String

            strSql = "Select FAQ.pGenRowID as pRowID, grp.MainDescr as FAQGroup, " & _
                " FAQ.MainDescr as FAQQuestion, FAQ.chrVal1 as FAQAnswer, " & _
                " '' As ImageName, '' As ImageExtn, '' As FileIcon " & _
                " From GenMst FAQ " & _
                " Inner Join GenMst grp on grp.GenID = '090' And grp.pGenRowID = FAQ.chrVal3 And grp.recEnable = 1 " & _
                " Where FAQ.GenID = '095' And FAQ.recEnable = 1 "

            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (grp.MainDescr Like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or FAQ.MainDescr Like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or FAQ.chrVal1 Like '%" & Replace(txtSearch.Value, "'", "''") & "%') "
            End If
            strSql &= " Order by grp.numVal1, grp.pGenRowID, FAQ.numVal1, FAQ.pGenRowID "

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
        End Sub
        Private Sub LoadDownloads()
            Dim strSql As String

            strSql = "Select FAQ.pGenRowID as pRowID, grp.MainDescr as FAQGroup, " & _
                " FAQ.MainDescr + (Case When FAQ.NumVal7 > 0 Then ' [' + LTrim(Str(FAQ.NumVal7,10,0)) + ' KB]' Else '' End) As FAQQuestion, " & _
                " '' as FAQAnswer, " & _
                " ISNULL(FAQ.ImageName,'') As ImageName, ISNULL(FAQ.ImageExtn,'') As ImageExtn, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(FAQ.ImageExtn)),'') As FileIcon " & _
                " From GenMst FAQ " & _
                " Inner Join GenMst grp on grp.GenID = '260' And grp.pGenRowID = FAQ.chrVal3 And grp.recEnable = 1 " & _
                " Where FAQ.GenID = '265' And FAQ.recEnable = 1 "
            If Not CommonFxn.User.LoggedIn Or CommonFxn.User.ContactType > 0 Then strSql &= " And FAQ.numVal2 > 0"

            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (grp.MainDescr Like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or FAQ.MainDescr Like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or FAQ.ImageName Like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or FAQ.ImageExtn Like '%" & Replace(txtSearch.Value, "'", "''") & "%') "
            End If
            strSql &= " Order by grp.numVal1, grp.pGenRowID, FAQ.pGenRowID "

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
        End Sub
        Private Sub LoadSysData()
            Dim strSql As String

            strSql = "Select MainDescr As FAQGroup, SubDescr As FAQQuestion, ''  as FAQAnswer, " & _
                " '' As ImageName, '' As ImageExtn, '' As FileIcon " & _
                " From SysData22  where GenID = '84' And MainID = '" & intPageType & "' "

            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (MainDescr Like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or SubDescr Like '%" & Replace(txtSearch.Value, "'", "''") & "%' ) "
            End If
            strSql &= " Order by numVal1, MainID, SubID "

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
        End Sub

#End Region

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
            sbScript.Append(" InitJS('FAQS', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
