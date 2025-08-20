Imports System.IO
Namespace BuyerEaseBH

    Partial Class DataSplit
        Inherits System.Web.UI.Page
        Protected CommonFxn As CommonLayer.Common
        Private FrontObject As BuyerEaseBH.FrontCommon
        Private dtDataSplit As DataTable
        Private intPageSize, intSelectedPage, intTotalPages, IntDtFormat, intOpenMode As Integer
        Protected strQry, strOptionID, strpRowId, strRemoveStatus, strRefURL As String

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            ' ----- Initialize Form Variables ----------------------------------
            Ajax.Utility.RegisterTypeForAjax(GetType(DataSplit))

            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            ' ------------------------------------------------------------------

            ' ----- Load Data --------------------------------------------------
            FillData()
            ' ------------------------------------------------------------------

            Me.Title = "Data Split Master"

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim DataSet As New DataSet
            ' --- Build Query ----------------------------------------
            strQry = "Select * From DataSplitConfig Order By Seq desc "
            ' --------------------------------------------------------

            ' --- Load Data ------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtDataSplit = DataSet.Tables(0)
            ' --------------------------------------------------------
        End Sub
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dtDataSplit) Then Exit Sub

            Dim iLoop As Integer

            Dim blnDelete, blnEnable, blnDisable As Boolean

            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnEnable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
            blnDisable = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr style='height:32px;'>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderTopSilver'>&nbsp;Drive&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Base Folder&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Sub Folder&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;From Date&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;To Date&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------

            For iLoop = 0 To dtDataSplit.Rows.Count - 1

                Response.Write("<tr style='height:22px;'>")

                ' Drive
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(Trim(dtDataSplit.Rows(iLoop).Item("Drive")))
                Response.Write("</td>")

                ' Base Folder
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(Trim(dtDataSplit.Rows(iLoop).Item("BaseFolderName")))
                Response.Write("</td>")

                ' Sub Folder
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(Trim(dtDataSplit.Rows(iLoop).Item("FolderName")))
                Response.Write("</td>")

                ' From Date
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtDataSplit.Rows(iLoop).Item("FromDate")))
                Response.Write("</td>")

                ' To Date
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dtDataSplit.Rows(iLoop).Item("ToDate")))
                Response.Write("</td>")

                Response.Write("</tr>")

            Next
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='6' align='right' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr></table>")
            ' ------------------------------------------------------------------------------------------
        End Sub

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetNewEntryFormHTML() As String
            Dim drive As System.IO.DriveInfo
            Dim sHtml = "<table id='tblNewEntry' width='100%'>" & _
                " <tr>" & _
                "   <td align='Left' class='questext2'> &nbsp;Choose Drive&nbsp; </td>" & _
                "   <td align='left'>" & _
                "       <select id='cboDrive' name='cboDrive' onchange='return ValidatePath();' class='InputBorder questext2' style='font-size:small; height: 22px;'>"

            ' Load Drive name
            For Each drive In System.IO.DriveInfo.GetDrives()
                If drive.DriveType = IO.DriveType.Fixed OrElse drive.DriveType = IO.DriveType.Removable Then
                    sHtml &= "<option value='" & drive.Name & "'>" & drive.Name & "</option>"
                End If
            Next

            sHtml &= "   </select>" & _
                "   </td>" & _
                " </tr>" & _
                " <tr>" & _
                "   <td align='Left' class='questext2'> &nbsp;Base Folder&nbsp;</td>" & _
                "   <td align='left'>" & _
                "       <input type='text' id='txtBaseFolder' name='txtBaseFolder' value='BuyerEaseData' onchange='return ValidatePath();'" & _
                "           class='InputBorder questext2' style='font-size:small; height: 17px;' />" & _
                "   </td>" & _
                " </tr>" & _
                " <tr>" & _
                "   <td align='Left' class='questext2'> &nbsp;Sub Folder&nbsp;</td>" & _
                "   <td align='left'>" & _
                "       <input type='text' id='txtSubFolder' name='txtSubFolder' value='" & DateTime.Now.Year & "' onchange='return ValidatePath();'" & _
                "           class='InputBorder questext2' style='font-size:small; height: 17px;' />" & _
                "   </td>" & _
                " </tr>" & _
                " <tr>" & _
                "   <td align='Left' class='questext2'> &nbsp;Full Path&nbsp;</td>" & _
                "   <td id ='tdFullPath' class='questext2 bold' name='tdFullPath' align='left'>" & _
                "   </td>" & _
                " </tr>" & _
                " <tr>" & _
                "   <td align='center' colspan='2'>" & _
                "      <br />" & _
                "      <button id='btnSubmit' name='btnSubmit' onclick='return callSubmit();' type='button'>Submit</button>" & _
                "   </td>" & _
                " </tr>" & _
                "</table>"
            Return sHtml
        End Function
#End Region

#Region " Save Data "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ValidatePath(ByVal Drive As String, ByVal BaseFolder As String, ByVal SubFolder As String) As String
            Dim basePath, subPath, outputPath, communityPath As String

            basePath = Path.Combine(Drive, BaseFolder)
            subPath = Path.Combine(basePath, SubFolder)
            outputPath = Path.Combine(subPath, "Output")
            communityPath = Path.Combine(subPath, "Community")

            If Directory.Exists(subPath) Then Return "Path already exists!" & vbNewLine & "Please enter different path.#0"

            ' ----- Create required directories --------------------------------
            Try
                ' ----- Create Base Folder -------------------------------------
                If Not Directory.Exists(basePath) Then Directory.CreateDirectory(basePath)

                ' ----- Create Sub Folder --------------------------------------
                If Not Directory.Exists(subPath) Then Directory.CreateDirectory(subPath)

                ' ----- Create Output Folder and Sub Folders --------------------------
                If Not Directory.Exists(outputPath) Then Directory.CreateDirectory(outputPath)
                If Not Directory.Exists(Path.Combine(outputPath, "Enclousers")) Then Directory.CreateDirectory(Path.Combine(outputPath, "Enclousers"))
                If Not Directory.Exists(Path.Combine(outputPath, "SRImage")) Then Directory.CreateDirectory(Path.Combine(outputPath, "SRImage"))
                If Not Directory.Exists(Path.Combine(outputPath, "EDI")) Then Directory.CreateDirectory(Path.Combine(outputPath, "EDI"))
                If Not Directory.Exists(Path.Combine(outputPath, "Comment")) Then Directory.CreateDirectory(Path.Combine(outputPath, "Comment"))
                If Not Directory.Exists(Path.Combine(outputPath, "Digitals")) Then Directory.CreateDirectory(Path.Combine(outputPath, "Digitals"))
                If Not Directory.Exists(Path.Combine(outputPath, "EDIImportImages")) Then Directory.CreateDirectory(Path.Combine(outputPath, "EDIImportImages"))
                If Not Directory.Exists(Path.Combine(outputPath, "TestReport")) Then Directory.CreateDirectory(Path.Combine(outputPath, "TestReport"))

                ' ----- Create Community Folder and Sub Folders -----------------------
                If Not Directory.Exists(communityPath) Then Directory.CreateDirectory(communityPath)
                If Not Directory.Exists(Path.Combine(communityPath, "images")) Then Directory.CreateDirectory(Path.Combine(communityPath, "images"))
                If Not Directory.Exists(Path.Combine(communityPath, "QRImages")) Then Directory.CreateDirectory(Path.Combine(communityPath, "QRImages"))
                If Not Directory.Exists(Path.Combine(communityPath, "Temp")) Then Directory.CreateDirectory(Path.Combine(communityPath, "Temp"))
                ' --------------------------------------------------------------

            Catch ex As Exception
                Return "Error! Unable to create required directories!#0"
            End Try
            ' ------------------------------------------------------------------

            ' ----- Add Entry in Database --------------------------------------
            Return Save(Drive, BaseFolder, SubFolder)

        End Function

        Private Function Save(ByVal Drive As String, ByVal BaseFolder As String, ByVal SubFolder As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            ' == Save Data ==============================================================================================
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                Return "DB Connectivity Failed!#0"
            End If

            strpRowId = CommonFxn.GenerateNewID("DataSplitConfig")
            strQry = "Insert Into DataSplitConfig (pRowID, LocID, Drive, BaseFolderName, FolderName, FromDate, recUser) " & _
                    " Values ( '" & strpRowId & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & Drive & "', " & _
                    " '" & Replace(BaseFolder, "'", "''") & "', " & _
                    " '" & Replace(SubFolder, "'", "''") & "', " & _
                    " getDate() , " & _
                    " '" & CommonFxn.User.ID & "' )"

            If CommonFxn.ExecuteQuery(strQry, strpRowId, "Insertion", "Data Split") < 0 Then
                strpRowId = ""
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return "Could Not Insert New DataSplit Path!#0"
            End If

            ' ----- Update Last Entry's ToDate field ---------------------------
            strQry = " Update DataSplitConfig Set " & _
                " ToDate = getDate(), " & _
                " recDt = getDate() " & _
                " Where pRowID = (select Top 1 tbl.pRowID from ( Select Top 2 pRowID, seq From DataSplitConfig Order by Seq desc) tbl Order by tbl.seq asc)" & _
                " And pRowID <> '" & strpRowId & "'"

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                'CommonFxn.ExecuteQuery("RollBack Tran")
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            ' ===========================================================================================================
            Return "Path successfully added.#1"

        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.DataSplit,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('DATASPLIT', DataSplit, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------           
           
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
