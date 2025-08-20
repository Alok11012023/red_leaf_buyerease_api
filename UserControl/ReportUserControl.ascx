<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1GridView" TagPrefix="cc2" %>
<%@ Control Language="VB" AutoEventWireup="false" ClassName = "ReportUserControl" CodeFile="ReportUserControl.ascx.vb" Inherits="BuyerEaseBH.UserControl_ReportUserControl" %>
<%@ Register Assembly="C1.Web.UI.Controls.2" Namespace="C1.Web.UI.Controls.C1Expander" TagPrefix="c1" %>



              <cc2:C1GridView ID ="gvReport" Width ="100%" VisualStyle="ArcticFox" AllowColMoving = false
				    UseEmbeddedVisualStyles=true AutoGenerateColumns=false runat ="server" PageSize=10  GridLines=Both 
                    ScrollSettings-ScrollMode=None 
                ScrollSettings-ScrollOrientation=Both AllowPaging=false
                    PagerSettings-Mode=Numeric  PagerSettings-Position =TopAndBottom  
                PagerStyle-HorizontalAlign=Center AllowColSizing="false" AllowGrouping="false" 
                AllowKeyboardNavigation="True" AllowSorting="false" CallbackOptions="All" 
                CssClass="C1GridView_ArcticFox" ShowFilter="false" HeaderStyle-BorderStyle="Solid" HeaderStyle-BorderWidth="1" HeaderStyle-Height="20" HeaderStyle-VerticalAlign="Middle" >
             

<PagerSettings Position="TopAndBottom"></PagerSettings>

<ScrollSettings ScrollMode="ScrollBar"></ScrollSettings>

                  
<PagerStyle HorizontalAlign="Center"></PagerStyle>
                   </cc2:C1GridView>
        
    
