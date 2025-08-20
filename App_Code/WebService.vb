Imports System.Web
Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports System.Data.SqlClient
Imports System.Collections.Generic
Imports System.Web.Script.Services
Imports BuyerEaseBH


' To allow this Web Service to be called from script, using ASP.NET AJAX, uncomment the following line.
' <System.Web.Script.Services.ScriptService()> _
<WebService(Namespace:="http://tempuri.org/")> _
<WebServiceBinding(ConformsTo:=WsiProfiles.BasicProfile1_1)> _
<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
<System.Web.Script.Services.ScriptService()> _
Public Class WebService

    Inherits System.Web.Services.WebService
    Public pConnection As New OutsideCon("") '' For Outside connection
    Public ds As DataSet
    
    <WebMethod()> _
    Public Function GetVendor(ByVal prefix As String) As String() '' Function For Auto Complete Vendor Added By Niraj 27 May 2015

        Dim Vendor As New List(Of String)()  '' Array For Return The Value
        Dim strQry As String
        strQry = ""
        strQry = "select Displayname, pRowID from assoheader where assotype='02' and recEnable = 1 and Displayname LIKE '%" & prefix & "%' " ''Query for find the vendor
        ds = pConnection.GetData(strQry)
        For Each datarow As DataRow In ds.Tables(0).Rows
            Vendor.Add(String.Format("{0}|{1}", datarow("displayname"), datarow("pRowID"))) '' Bind prow Id and Display Name in Data Row
        Next
        Return Vendor.ToArray()
    End Function

    <WebMethod()> _
    Public Function GetProduct(ByVal prefix As String) As String() '' Function For Auto Complete Product Added By Niraj 27 May 2015

        Dim Product As New List(Of String)()  '' Array For Return The Value
        Dim strQry As String
        strQry = ""
        strQry = "Select pGenRowID As pRowID, MainDescr As displayname From GenMst where GenID='035' and recEnable = 1 and MainDescr LIKE '%" & prefix & "%' " ''Query for find the Product
        ds = pConnection.GetData(strQry)
        For Each datarow As DataRow In ds.Tables(0).Rows
            Product.Add(String.Format("{0}|{1}", datarow("displayname"), datarow("pRowID"))) '' Bind prow Id and Display Name in Data Row
        Next
        Return Product.ToArray()
    End Function

    <WebMethod()> _
    Public Function GetTheme(ByVal prefix As String) As String() '' Function For Auto Complete Theme Added By Niraj 27 May 2015

        Dim Theme As New List(Of String)()  '' Array For Return The Value
        Dim strQry As String
        strQry = ""
        strQry = "Select pGenRowID As pRowID, ISnull(MainDescr,'') as displayname from GenMst where GenID='007' and recEnable = 1 and MainDescr LIKE '%" & prefix & "%' " ''Query for find the Theme
        ds = pConnection.GetData(strQry)
        For Each datarow As DataRow In ds.Tables(0).Rows
            Theme.Add(String.Format("{0}|{1}", datarow("displayname"), datarow("pRowID"))) '' Bind prow Id and Display Name in Data Row
        Next
        Return Theme.ToArray()
    End Function

    '<WebMethod()> _
    'Public Function GetDesigner(ByVal prefix As String) As String() '' Function For Auto Complete Theme Added By Niraj 27 May 2015

    '    Dim StrArray() As String

    '    If prefix <> "" Then

    '        StrArray = prefix.Split("~")

    '    End If


    '    Dim Theme As New List(Of String)()  '' Array For Return The Value
    '    Dim strQry As String
    '    strQry = ""

    '    If StrArray(1) <> "" And StrArray(1) = 2 Then

    '        strQry = "Select sh.pRowID As pRowID, ISnull(sh.UserName,'') As displayname From SubTeamHeader sh  Inner Join TeamDtl td On td.SubTeamID = sh.pRowID And td.TeamHdrID = '" & StrArray(2) & "'  Where sh.UserType in ('11')  and sh.UserName LIKE '%" & StrArray(0) & "%'" ''Query for Designer AutoComplete

    '    ElseIf StrArray(1) <> "" And StrArray(1) = 1 Then

    '        strQry = "SELECT sd.pRowID As pRowID, ISnull(sd.UserName,'') As displayname FROM SubTeamDetail sd  WHERE sd.SubTeamHdrID = '" & StrArray(2) & "' and sd.UserName LIKE '%" & StrArray(0) & "%'" ''Query Mr Designer 
    '    End If


    '    ds = pConnection.GetData(strQry)
    '    For Each datarow As DataRow In ds.Tables(0).Rows
    '        Theme.Add(String.Format("{0}|{1}", datarow("displayname"), datarow("pRowID"))) '' Bind prow Id and Display Name in Data Row
    '    Next
    '    Return Theme.ToArray()
    'End Function


End Class


