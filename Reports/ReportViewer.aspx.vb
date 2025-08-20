Namespace BuyerEaseBH

    Partial Class ReportViewerPage
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Dim RepPDfView As PDFReportFunction

        Public ds As DataSet
        Public dtHdr, dtDtl As DataTable
        Dim rptObject As New CrystalDecisions.CrystalReports.Engine.ReportDocument
        Public intOpenMode, intReqFrom, intDtFormat As Integer
        Public strOptionID, strParamInfo, arrParamInfo(), strQuery, strReportName, _
        strRptType, strMoreCriteria, strURepID, strMaterialType, strMailRptName, SprowID As String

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
            Me.Title = "Report Viewer"
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            strOptionID = Trim(Request("OptionID"))
            strParamInfo = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strRptType = Trim(Request("rptType"))
            strMoreCriteria = Trim(Request("MoreCriteria"))
            strURepID = Trim(Request("URepID"))     'pRowID of configured Report
            SprowID = Trim(Request("pRowID"))
            intOpenMode = Val(Request("OpenMode"))
            strMaterialType = IIf(Val(strOptionID) = "302022000", "0", "1")     'Amit Tiwari - 10-Oct-2014 - 0 - Stock Transaction(Raw Material), 1 - Stock Transaction(Finished Goods)

            'added a new optional parameter strMaterialType for checking RM or FG 
            RepPDfView = New PDFReportFunction(CommonFxn, Trim(strRptType), strParamInfo, strMoreCriteria, intOpenMode, strURepID, strMaterialType, SprowID)
            strReportName = RepPDfView.ReportName

            Dim strFilePath, strRedirectPath As String
            Dim strMailRowID As String
            ' Exporting Report
            If Trim(RepPDfView.ReportName) <> "" And intOpenMode > 0 Then
                If intOpenMode = 2 Then
                    Dim MailObj As New SendingMails(CommonFxn)
                    strFilePath = "Temp\" & strReportName
                    strMailRowID = MailObj.DraftMail(strReportName, strReportName, strFilePath)
                    strMailRptName = RepPDfView.ReportName.Replace(".", " ")
                    strRedirectPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Email/SendEmail.aspx?OptionId=" & strOptionID & "&pRowID=" & strMailRowID & "&Mode=1&Param=&URepID=" & strRptType & "&URepName=" & strMailRptName & "&Attach=" & strReportName & ""
                    Response.Redirect(strRedirectPath)
                Else
                    strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & strReportName
                    Response.Redirect(strFilePath)
                    Exit Sub
                End If
            End If

            If strRptType <> "" Then
                If InStr("__PISHEET_BUYER__PISHEET_VENDOR__", "__" & UCase(strRptType) & "__") > 0 Then

                    'ReportViewer1 = RepPDfView.rpt
                    ReportViewer1.Visible = True
                    CrystalReportViewer1.Visible = False
                    ReportViewer1.LocalReport.ReportPath = RepPDfView.rpt.LocalReport.ReportPath
                    ReportViewer1.ProcessingMode = Microsoft.Reporting.WebForms.ProcessingMode.Local

                    ReportViewer1.LocalReport.DataSources.Clear()
                    For Each Data As Microsoft.Reporting.WebForms.ReportDataSource In RepPDfView.rpt.LocalReport.DataSources
                        ReportViewer1.LocalReport.DataSources.Add(Data)
                    Next


                    ReportViewer1.AsyncRendering = False
                    ReportViewer1.LocalReport.Refresh()

                Else
                    CrystalReportViewer1.Visible = True
                    ReportViewer1.Visible = False
                    CrystalReportViewer1.ReportSource = RepPDfView.rptObject
                End If

            End If

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub Page_Unload(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Unload
            rptObject.Close()
            rptObject.Dispose()
            If Not IsNothing(RepPDfView) Then
                RepPDfView.rptObject.Close()
                RepPDfView.rptObject.Dispose()
            End If
        End Sub

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('REPORTVIEWER', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
