Namespace BuyerEaseBH

    Partial Class UploadFile
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon

        Public strOptionID, strContextIDString, strContextType, strContextString, strRemoveStatus As String
        Public intMode, intIsMandatory, intDtFormat As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(UploadFile))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strContextType = Trim(Request("ContextType"))
            strContextIDString = FrontObject.FixURL(Trim(Request("ContextIDString")))
            strContextString = FrontObject.FixURL(Trim(Request("ContextString")))
            intMode = Val(Request("Mode"))
            intIsMandatory = Val(Request("IsMandatory"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not Page.IsPostBack Then
                FrontObject.FillSysData(cboFileType, "11", strContextType)
                cboFileType.Visible = intMode > 0 And cboFileType.Items.Count > 1
            End If

            btnUpload.Attributes.Add("onclick", "return SaveValues()")
            Me.Title = "Enclosures " & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim iLoop As Integer
            Dim strFile, strFileName, strFileExtn, arrVal(), strTitle, strTemp As String

            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName

            arrVal = Split(strFile, "\")
            strFileName = Trim(arrVal(UBound(arrVal)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            arrVal = Split(strFileName, ".")
            strFile = Trim(arrVal(0))
            strFileExtn = Trim(arrVal(UBound(arrVal)))
            ' --------------------------------------------------------------------

            ' -- Save File Details -----------------------------------------------
            ErrorCode2Msg("")
            strTitle = Trim(Request("txtTitle"))
            arrVal = Split(strContextIDString, "|")
            For iLoop = 0 To arrVal.Length - 1
                If Trim(arrVal(iLoop)) = "" Then Continue For

                strTemp = SaveEnclDetails(arrVal(iLoop), strFileName, strFileExtn, strTitle, strFile)

                strRemoveStatus &= IIf(Trim(strRemoveStatus) <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) _
                    & "`" & FrontObject.removeZeros(Trim(arrVal(iLoop)), 3) _
                    & "`" & strTemp

            Next
            ' --------------------------------------------------------------------

            If Trim(lblErrorMsg.Text) = "" Then ErrorCode2Msg("File has been uploaded successfully.")

        End Sub
        Private Function SaveEnclDetails(ByVal strContextID As String, ByVal strFileName As String, ByVal strFileExtn As String, ByVal strTitle As String, ByVal strActualName As String) As String
            Dim strFile, strQry, strNewID As String

            If Trim(strContextID) = "" Or Trim(strFileName) = "" Or Trim(strFileExtn) = "" Or Trim(strActualName) = "" Then Return "Incorrect Parameters"
            If Trim(strTitle) = "" Then strTitle = strActualName

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Return "DB connectivity failed!"
            End If

            strNewID = CommonFxn.GenerateNewID("Enclosures")

            ' -- Upload File to Server -------------------------------------------
            strFileName = strNewID & "." & strFileExtn
            'strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Enclousers\" & Trim(strFileName)
            strFile = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "Enclousers\" & Trim(strFileName)
            Try
                inpfileup.PostedFile.SaveAs(strFile)

            Catch ex As Exception
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg(ex.Message)
                Return ex.Message
            End Try
            ' --------------------------------------------------------------------

            strQry = " Insert Into Enclosures ( pRowID, LocID, ContextID, ContextType, " & _
                " EnclType, Title, IsMandatory, ImageName, ImageExtn, FileName, recUser, ImagePathID ) " & _
                " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strContextID & "', '" & strContextType & "', " & _
                " '" & cboFileType.SelectedValue & " ', '" & Replace(strTitle, "'", "''") & "', " & _
                " " & intIsMandatory & ", " & _
                " '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " '" & Replace(Trim(strFileExtn), "'", "''") & "', " & _
                " '" & Replace(strActualName, "'", "''") & "', " & _
                " '" & CommonFxn.User.ID & "', " & _
                " " & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & _
                " )"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Insert Enclosure")
                Return "Could not Insert Enclosure"
            End If
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            Return ""
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UploadFile,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('UPLOADFILE', UploadFile, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '' ---- Populate Title --------------------------------------------------
            sbScript.Append("function PopulateTitle() {" & vbNewLine)
            sbScript.Append("   var sVal, arr, arr1;" & vbNewLine)

            sbScript.Append("   sVal = GetValueByID('txtTitle');" & vbNewLine)
            sbScript.Append("   if(!IsBlank(sVal)) return;" & vbNewLine)

            sbScript.Append("   sVal = GetValueByID('" & inpfileup.ClientID & "');" & vbNewLine)
            sbScript.Append("   if(IsBlank(sVal)) return;" & vbNewLine)

            sbScript.Append("   arr = sVal.split('\\');" & vbNewLine)
            sbScript.Append("   sVal = arr[arr.length-1];" & vbNewLine)
            sbScript.Append("   arr = sVal.split('.');" & vbNewLine)
            sbScript.Append("   for(i = 0, sVal = ''; i < arr.length - 1; i++) " & vbNewLine)
            sbScript.Append("       sVal += ( IsBlank(sVal) ? '' : '.') + arr[i];" & vbNewLine)
            sbScript.Append("   sVal = SetValueByID('txtTitle', '', sVal);" & vbNewLine)

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Save Values -----------------------------------------------------
            sbScript.Append("function SaveValues() {" & vbNewLine)
            sbScript.Append("   var oObj;" & vbNewLine)

            sbScript.Append("   oObj = GetObjectByID('txtTitle');" & vbNewLine)
            sbScript.Append("   if(oObj != null && IsBlank(oObj.value))" & vbNewLine)
            sbScript.Append("   { alert('Please specify Enclosure Title.'); oObj.focus(); return false;  }" & vbNewLine)

            sbScript.Append("   oObj = GetObjectByID('" & inpfileup.ClientID & "');" & vbNewLine)
            sbScript.Append("   if(oObj != null && IsBlank(oObj.value))" & vbNewLine)
            sbScript.Append("   { alert('Please select a File to Upload.'); oObj.focus(); return false;  }" & vbNewLine)

            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(480, 240, true); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
