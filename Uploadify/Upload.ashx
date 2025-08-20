<%@ WebHandler Language="VB" Class="Upload" %>

Imports System.Web
Imports System.IO

Public Class Upload : Implements IHttpHandler
    
    Public Sub ProcessRequest(ByVal context As HttpContext) Implements IHttpHandler.ProcessRequest

        'context.Response.ContentType = "text/plain"
        'Dim uploadFiles As HttpPostedFile = context.Request.Files("Filedata")
        'Dim fileExtn As String = Path.GetExtension(uploadFiles.FileName)
        'Dim qstrFileIndex As Integer = CInt(HttpContext.Current.Session("fileIndex").ToString())
        'Dim qstrFileName As String = HttpContext.Current.Request.QueryString("fileName")
        'Dim strFileName() As String = qstrFileName.Split("|")
        'Dim pathToSave As String = HttpContext.Current.Server.MapPath("~/UploadFiles/") & strFileName(qstrFileIndex) & fileExtn 
        'uploadFiles.SaveAs(pathToSave)
        'HttpContext.Current.Session("fileIndex") = CInt(HttpContext.Current.Session("fileIndex").ToString()) + 1
        
        '=====================================================================================================
        context.Response.ContentType = "text/plain"
        Dim uploadFiles As HttpPostedFile = context.Request.Files("Filedata")
        If IsNothing(uploadFiles) Then
            If (context.Request.Files.Count > 0) Then
                uploadFiles = context.Request.Files(0)
            End If
        End If
        Dim pathToSave As String = HttpContext.Current.Server.MapPath("~/Community/Temp/") & uploadFiles.FileName
        uploadFiles.SaveAs(pathToSave)
        '=====================================================================================================
    End Sub
 
    Public ReadOnly Property IsReusable() As Boolean Implements IHttpHandler.IsReusable
        Get
            Return False
        End Get
    End Property

End Class