Namespace BuyerEaseBH
    Partial Class ProcessData
        Inherits System.Web.UI.Page

        Dim EDIDSRImport As EDIDSRImport
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strProfileID, strFileLogID As String
        Public intCurrentRecord, intProcessOn, intTotalRecords As Integer
        Public myThread As System.Threading.Thread
        Public Dataset As New DataSet
        Public dtDtl As DataTable
        Public ds As New DataSet

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim strFile As String

            CommonFxn = Session("CommonFxn")
            strFileLogID = Trim(Request("FileLogID"))
            strProfileID = Trim(Request("ProfileID"))
            intProcessOn = Val(Request("hdProcessOn"))

            If intProcessOn > 1 Then Exit Sub

            Try
                EDIDSRImport = Session("tEDIDSRImport")
                If IsNothing(EDIDSRImport) Then
                    EDIDSRImport = New EDIDSRImport(strFileLogID, strProfileID, CommonFxn)
                    Session("tEDIDSRImport") = EDIDSRImport
                    myThread = New System.Threading.Thread(AddressOf ImportEDI)
                    myThread.Priority = System.Threading.ThreadPriority.Highest
                    myThread.Start()
                    intProcessOn = 1
                Else
                    intTotalRecords = EDIDSRImport.TotalRecords
                    intCurrentRecord = EDIDSRImport.CurrentRecord
                    strFile = EDIDSRImport.LogFileName
                    If EDIDSRImport.JobDone Then
                        intProcessOn = 2
                        EDIDSRImport = Nothing
                        ' myThread.Abort()
                        Session("tEDIDSRImport") = Nothing
                        If Trim(strFile) <> "" Then Response.Redirect(strFile)
                        Exit Sub
                    End If
                End If
            Catch ex As Exception
            End Try
            Me.Title = "Process Data"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub ImportEDI()
            EDIDSRImport.ImportFromFilesViaOleDB()

            'If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~12")) < 1 Then
            '    EDIDSRImport.ImportFromFiles()
            'Else
            '    EDIDSRImport.ImportFromFilesOpenXML()
            'End If
        End Sub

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
            sbScript.Append(" InitJS('PROCESSDATA', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace

