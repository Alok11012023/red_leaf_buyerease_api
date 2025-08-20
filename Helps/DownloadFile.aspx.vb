Imports Ionic.Zip
Imports System.IO
Namespace BuyerEaseBH

    Partial Class DownloadFile
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public strFileName, strPathToken, strHeaderID, strFileTitle, strModule, strSubPath As String
        Public intWidth, intHeight As Integer
        Private blnDoNotOpen As Boolean
        Private ds As DataSet
        Private dt As DataTable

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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strFileName = Trim(Request("FileName"))
            strPathToken = Trim(Request("PathToken"))
            blnDoNotOpen = Val(Request("DoNotOpen")) > 0
            strHeaderID = Trim(Request("ID"))
            strModule = Trim(Request("Module"))
            strFileTitle = Trim(Request("DownloadFileTitle"))

            If Not String.IsNullOrEmpty(strFileName) Then
                DownloadSingleFile()
                Exit Sub
            End If

            If Not String.IsNullOrEmpty(strHeaderID) Then
                DownloadFilesAsZip(strModule, strHeaderID)
                Exit Sub
            End If

            Me.Title = "Download File"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub DownloadSingleFile()
            If Trim(strFileName) = "" Then Me.ErrorResult() : Exit Sub
            strFileName = Path.Combine(CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath, strPathToken), strFileName)

            If Trim(strPathToken) = "" Then
                strFileName = Server.MapPath(strFileName)
            End If

            If Not File.Exists(strFileName) Then Exit Sub
            If String.IsNullOrEmpty(strFileTitle) Then
                strFileTitle = strFileName
            End If
            With Response
                .AddHeader("Content-disposition", "inline;filename=" & Path.GetFileName(strFileTitle))
                .ContentType = GetContentType(IIf(blnDoNotOpen, "##", Path.GetExtension(strFileName).ToLower()))
                .BinaryWrite(File.ReadAllBytes(strFileName))
                .End()
            End With
        End Sub

        Private Sub DownloadFilesAsZip(ByVal ModuleName As String, ByVal ID As String)

            ' ----- Load Data --------------------------------------------------- 
            dt = LoadData(ModuleName, ID)

            If IsNothing(dt) OrElse dt.Rows.Count < 1 Then Exit Sub

            strPathToken = "" : strFileName = ""

            ' ----- Create Zip File ---------------------------------------------
            Using zip As New ZipFile()
                zip.AlternateEncodingUsage = ZipOption.AsNecessary
                Dim fileCount As Int16 = 0
                For i = 0 To dt.Rows.Count - 1
                    strPathToken = Trim(dt.Rows(i)("ImagePathID"))
                    strFileName = Path.Combine(CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath, strPathToken), strSubPath)
                    strFileName = strFileName & "/" & Trim(dt.Rows(i)("ImgName"))

                    If strPathToken = "" Then
                        strFileName = Server.MapPath(strFileName)
                    End If

                    If File.Exists(strFileName) Then
                        zip.AddFile(strFileName, "")
                        fileCount += 1
                    End If
                Next
                If fileCount < 1 Then Exit Sub

                ' ----- Download Zip File ---------------------------------------
                Response.Clear()
                Response.BufferOutput = False
                Dim zipName As String = [String].Format("Zip_{0}.zip", ModuleName & "_" & ID)
                Response.ContentType = "application/zip"
                Response.AddHeader("content-disposition", "attachment; filename=" + zipName)
                zip.Save(Response.OutputStream)
                Response.[End]()
                ' ---------------------------------------------------------------
            End Using
        End Sub

        Private Function LoadData(ByVal ModuleName As String, ByVal ID As String) As DataTable
            Dim strQry As String
            strQry = "" : strSubPath = ""

            Select Case ModuleName.ToUpper()
                Case "QRIMAGES"
                    strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.Title,'') As ImgTitle, ISNULL(QRDtl.ImageSymbol,'') As ImageSymbol," & _
                        "       ISNULL(QRDtl.ImageName,'') As ImgName, ISNULL(QRDtl.ImageExtn,'') As ImageExtn, " & _
                        "       dbo.GetCharSequence(ISNULL(QRDtl.ImageSqn,0), 0) As ImageSqn, 1 As IsSelected, 0 As recDirty, ISNULL(QRDtl.ImagePathID,'') ImagePathID " & _
                        " FROM QRPOItemDtl_Image QRDtl " & _
                        " INNER JOIN QRFeedbackhdr QRHdr on QRHdr.pRowID = QRDtl.QRHdrID " & _
                        " WHERE QRDtl.QRPOItemHdrID = '" & Trim(ID) & "' " & _
                        " ORDER BY QRDtl.pRowID "
                    strSubPath = "Community/QRImages"
            End Select

            If String.IsNullOrEmpty(strQry) Then Return Nothing

            ds = CommonFxn.GetData(strQry)
            If IsNothing(ds) OrElse ds.Tables.Count < 1 Then Return Nothing
            Return ds.Tables(0)
        End Function

        Private Function GetContentType(ByVal Ext As String) As String
            Select Case Ext
                Case ".asf"
                    GetContentType = "video/x-ms-asf"
                Case ".avi"
                    GetContentType = "video/avi"
                Case ".doc"
                    GetContentType = "application/msword"
                Case ".zip"
                    GetContentType = "application/zip"
                Case ".xls"
                    GetContentType = "application/vnd.ms-excel"
                Case ".gif"
                    GetContentType = "image/gif"
                Case ".jpg", ".jpeg"
                    GetContentType = "image/jpeg"
                Case ".png"
                    GetContentType = "image/png"
                Case ".wav"
                    GetContentType = "audio/wav"
                Case ".mp3"
                    GetContentType = "audio/mpeg3"
                Case ".mpg", "mpeg"
                    GetContentType = "video/mpeg"
                Case ".rtf"
                    GetContentType = "application/rtf"
                Case ".pdf"
                    GetContentType = "application/pdf"
                Case ".htm", "html"
                    GetContentType = "text/html"
                Case ".txt"
                    GetContentType = "text/plain"
                Case ".asp"
                    GetContentType = "text/asp"
                Case ".xlsx"
                    GetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

                    'Handle All Other Files
                Case Else
                    GetContentType = "application/octet-stream"
            End Select

        End Function

        Private Sub ErrorResult()
            Response.Clear()
            Response.StatusCode = 404
            Response.End()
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
            sbScript.Append(" InitJS('DOWNLOADFILE', DownloadFile, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class

End Namespace
