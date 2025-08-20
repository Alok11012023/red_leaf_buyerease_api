Namespace BuyerEaseBH

    Partial Class SystemConfigEntryAddOn
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public strOptionID, strConfigID, strConfigMainID, strConfigSubID, strContextString, strAddOnInfo, strURAddOnInfo, strIdx, strReturnField, sC1Win, strInfo As String
        Public intMode, intSaveSuccess As Int16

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
            Ajax.Utility.RegisterTypeForAjax(GetType(SystemConfigEntryAddOn))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)


            strOptionID = Trim(Request("OptionID"))
            strConfigID = Trim(Request("ConfigID"))
            strConfigMainID = Trim(Request("ConfigMainID"))
            strConfigSubID = Trim(Request("ConfigSubID"))
            strContextString = Trim(Request("ContextString"))
            strAddOnInfo = Trim(Request("AddOnInfo"))
            strURAddOnInfo = Trim(Request("URAddOnInfo"))
            strIdx = Val(Request("Idx"))

            sC1Win = Trim(Request("__gsC1Win"))
            strReturnField = "hdurAddOnInfo" & IIf(strIdx >= 0, "[" & Format(Val(strIdx), "0") & "]", "")
            strInfo = Trim(Request("Info"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strConfigID), 2, 0)

            ErrorCode2Msg()

            Me.Title = "Add-on Info" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))


        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub


#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strFile, strFileName, strFileExtn, xtr() As String

            strURAddOnInfo = Trim(Request("hdSaveDtl"))

            If IsNothing(inpfileup.PostedFile.FileName) Then intSaveSuccess = 1 : Exit Sub
            If Trim(inpfileup.PostedFile.FileName) = "" Then intSaveSuccess = 1 : Exit Sub

            ' -- Get File Details ------------------------------------------------
            strFileName = "" : strFileExtn = ""
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))
            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' --------------------------------------------------------------------

            ' -- Upload Image ----------------------------------------------------
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                & "" & "HomeImg" & strConfigSubID & "." & strFileExtn
            Try
                inpfileup.PostedFile.SaveAs(strFile)

            Catch ex As Exception
                ErrorCode2Msg(Err.Description)
                Exit Sub
            End Try
            ' --------------------------------------------------------------------
            intSaveSuccess = 1
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POWizard,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SYSTEMCONFIGENTRYADDON', SystemConfigEntryAddOn, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- Return To Parent ------------------------------------------------
            sbScript.Append("function ReturnToParent() {" & vbNewLine)
            If Trim(strReturnField) <> "" Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("       if(parent != null && parent.document != null && parent.document.Form1 != null && parent.document.Form1." & strReturnField & " != null)" & vbNewLine)
                    sbScript.Append("       parent.document.Form1." & strReturnField & ".value = GetValueByID('hdSaveDtl');" & vbNewLine)
                Else
                    sbScript.Append("       if(window.opener.document.Form1 != null && window.opener.document.Form1." & strReturnField & " != null)" & vbNewLine)
                    sbScript.Append("       window.opener.document.Form1." & strReturnField & ".value = GetValueByID('hdSaveDtl');" & vbNewLine)
                End If
            End If
            sbScript.Append("  jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   ReturnToParent();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '" & IIf(Trim(strInfo.IndexOf("I~") >= 0), "500", "350") & "~" & IIf(Trim(strInfo.IndexOf("I~") >= 0), "400", "150") & "'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', 'Add-on Info" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString)) & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(" & IIf(Trim(strInfo.IndexOf("I~") >= 0), "500", "350") & ", " & IIf(Trim(strInfo.IndexOf("I~") >= 0), "400", "150") & ", true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

    End Class

End Namespace
