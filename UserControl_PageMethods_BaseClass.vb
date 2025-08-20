Imports BuyerEaseBH
Imports System
Imports System.Collections.Generic
Imports System.Web
Imports System.Reflection
Imports System.Text
Imports System.Web.UI
Imports System.Web.Services
Imports System.Web.Script.Services
Imports System.Web.Script.Serialization

Namespace BuyerEaseBH
    Public Class UserControl_PageMethods_BaseClass
        Inherits System.Web.UI.UserControl
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        ' <summary>
        ' Raises the <see cref="E:System.Web.UI.Control.PreRender"/> event.
        ' </summary>
        ' <param name="e">An <see cref="T:System.EventArgs"/> object that contains the event data.</param>
        Protected Overrides Sub OnPreRender(e As EventArgs)
            MyBase.OnPreRender(e)
            RegisterUserControlWebMethods()
        End Sub

        ' <summary>
        ' Registers the user control web methods tagged with the UserControlWebMethodAttribute
        ' </summary>
        Private Sub RegisterUserControlWebMethods()
            For Each method As MethodInfo In Me.GetType().GetMethods(BindingFlags.Static Or BindingFlags.Public Or BindingFlags.InvokeMethod)
                If method.GetCustomAttributes(GetType(UserControl_PageMethods_ScriptMethodAttribute), True).Length > 0 Then
                    RegisterUserControlWebMethod(method)
                End If
            Next

            Dim baseType As Type = Me.GetType().BaseType
            If baseType IsNot Nothing AndAlso (baseType.Namespace Is Nothing OrElse Not baseType.Namespace.StartsWith("System")) Then
                For Each method As MethodInfo In baseType.GetMethods(BindingFlags.[Static] Or BindingFlags.[Public] Or BindingFlags.InvokeMethod)
                    If method.GetCustomAttributes(GetType(UserControl_PageMethods_ScriptMethodAttribute), True).Length > 0 Then
                        RegisterUserControlWebMethod(method)
                    End If
                Next
            End If
        End Sub

        ' <summary>
        ' Registers a user control web method based on the methodInfo signature through reflection.
        ' </summary>
        ' <param name="method">The method.</param>
        ' <remarks>AJAX Voodoo!</remarks>
        Private Sub RegisterUserControlWebMethod(method As MethodInfo)
            Dim blockName As String = String.Concat(method.Name, "_webMethod_uc")

            Dim funcBuilder As New StringBuilder()
            funcBuilder.Append("function ")
            funcBuilder.Append(method.Name)
            funcBuilder.Append("(successCallback,failureCallback")
            For Each par As System.Reflection.ParameterInfo In method.GetParameters()
                funcBuilder.AppendFormat(",{0}", par.Name)
            Next
            'For Each par As var In method.GetParameters()
            '    funcBuilder.AppendFormat(",{0}", par.Name)
            'Next
            funcBuilder.Append("){if(PageMethods.PageServiceRequest){try{var parms=[];for(var i=2;i<arguments.length;i++){parms.push(arguments[i]);}PageMethods.PageServiceRequest(")
            funcBuilder.AppendFormat("'{0}','{1}'", method.DeclaringType.AssemblyQualifiedName, method.Name)
            funcBuilder.Append(",parms,successCallback,failureCallback);}catch(e){alert(e.toString());}}}")

            ScriptManager.RegisterClientScriptBlock(Me, Me.GetType(), blockName, funcBuilder.ToString(), True)
        End Sub
    End Class

    Public Class UserControl_PageMethods_BasePage
        Inherits System.Web.UI.Page
        ' <summary>
        ' Raises the <see cref="E:System.Web.UI.Control.Init"/> event to initialize the page.
        ' </summary>
        ' <param name="e">An <see cref="T:System.EventArgs"/> that contains the event data.</param>
        Protected Overrides Sub OnInit(e As EventArgs)
            MyBase.OnInit(e)
            RegisterPageServiceRequestProxy()
        End Sub

        ' <summary>
        ' Registers the page service request proxy. This is used by any user controls and/or master pages that also want to
        ' encapsulate web methods without having to put all of them in the page.
        ' </summary>
        ' <remarks>AJAX Voodoo!</remarks>
        Private Sub RegisterPageServiceRequestProxy()
            ScriptManager.RegisterClientScriptBlock(Me, [GetType](), "PageServiceRequestProxy", "function InvokeServiceRequest(typeName,methodName,successCallback,failureCallback){if(PageMethods.PageServiceRequest){try{var parms=[];for(var i=4;i<arguments.length;i++){parms.push(arguments[i]);}PageMethods.PageServiceRequest(typeName,methodName,parms,successCallback,failureCallback);}catch(e){alert(e.toString());}}}", True)
        End Sub

        ' <summary>
        ' Creates a generic ScriptMethod for use on ANY public static method, whether it is in a UserControl, MasterPage or some other random place.
        ' </summary>
        ' <param name="typeName">Name of the type.</param>
        ' <param name="methodName">Name of the method.</param>
        ' <param name="args">The args.</param>
        ' <returns>The string/value type result OR a JSON serialized instance of the object returned by the target of the invocation.</returns>
        <WebMethod(EnableSession:=True)> _
        <ScriptMethod(ResponseFormat:=ResponseFormat.Json, UseHttpGet:=False)> _
        Public Shared Function PageServiceRequest(typeName As String, methodName As String, args As Object()) As String
            Dim ctl As Type = Type.[GetType](typeName)
            If ctl IsNot Nothing Then
                Dim o As Object = ctl.InvokeMember(methodName, System.Reflection.BindingFlags.[Static] Or System.Reflection.BindingFlags.InvokeMethod Or System.Reflection.BindingFlags.[Public] Or System.Reflection.BindingFlags.IgnoreCase, Nothing, Nothing, If(args, New Object() {}))
                If o IsNot Nothing Then
                    If TypeOf o Is String OrElse o.[GetType]().IsValueType Then
                        Return o.ToString()
                    End If
                    ' If it is a string or value type, return a string
                    ' If it is a complex object, return a serialized version of it.
                    Dim serializer As New JavaScriptSerializer()
                    ' allow anonymous types, etc
                    Return serializer.Serialize(o)
                End If
            End If
            Return "{}"
            ' return an empty JSON object
        End Function
    End Class

    <AttributeUsage(AttributeTargets.All)> _
    Public Class UserControl_PageMethods_ScriptMethodAttribute
        Inherits Attribute
        ' <summary>
        ' Initializes a new instance of the <see cref="UserControl_PageMethods_ScriptMethodAttribute"/> class.
        ' </summary>
        Public Sub UserControl_PageMethods_ScriptMethodAttribute()
        End Sub
    End Class
End Namespace

