Imports Microsoft.VisualBasic
Imports System.IO
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Partial Public Class Inspection_Excel

    Private MISReportFx As MISReports
    Public CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Dim CommonXML As New XMLCommon
    Public POFxn As POClass
    Public CommonHTML As New HTMLCommon

    Private openXMLCommon As OpenXMLCommon
    Private xlsDoc As SpreadsheetDocument

    Public ds, ds1, ds2, ds3 As DataSet
    Public dtImage As DataTable
    Public intReqFrom, intDtFormat As Integer
    Public strOptionID, strpRowID, strParamInfo, strQuery, strQueryDefect, strAttachment, strMoreCriteria, strReportName, strRptType, _
        _strFilePath, _strFileName, strRedirectPath, strPoItemNo, str, strSheetName, strValue, strCompanyImage As String
    Public dr() As DataRow
    '------------------------------------------------------------------------------------       
    Dim intReportMode As Integer
    Dim ExcelObj As Excel.Application
    Dim ws1, ws2 As Excel.Worksheet
    Dim strExcelFilePath, strExcelFileName As String
    '------------------------------------------------------------------------------------
    Public blnDrillStop, blnRefresh As Boolean
    Private colIndex, rowIndex, styleIndex As Integer

    Public Sub New(ByVal objCommon As CommonLayer.Common, ByVal strFilePath As String, ByVal strFileName As String)
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        openXMLCommon = New OpenXMLCommon(CommonFxn)
        _strFilePath = strFilePath
        _strFileName = strFileName
        strCompanyImage = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & Trim(getCompanyImage())
    End Sub


    Private Function getCompanyImage() As String
        Dim strQuery As String
        Dim ds As DataSet
        ds = Nothing
        strQuery = ""
        strQuery = ""

        strQuery = " Select case ISNULL(ur.AddonInfo,'') when '' then left(substring(sys.AddonInfo,9,len(sys.Addoninfo)),charindex('|',substring(sys.AddonInfo,9,len(sys.Addoninfo)))-1) " & _
          " else left(substring(ur.AddonInfo,9,len(ur.Addoninfo)),charindex('|',substring(ur.AddonInfo,9,len(ur.Addoninfo)))-1) end As ImageName " & _
          " From sysData22 sys " & _
          " Left Join userdata22 ur on ur.GenID = sys.GenID And ur.MainID = sys.MainID And ur.SubID = sys.SubID " & _
          " where sys.genid='21' and sys.subid='02' "
        ds = CommonFxn.GetData(strQuery)
        If IsNothing(ds) Then getCompanyImage = ""

        getCompanyImage = ds.Tables(0).Rows(0).Item("ImageName")

    End Function

End Class
