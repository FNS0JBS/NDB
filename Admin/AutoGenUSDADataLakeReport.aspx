<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="AutoGenUSDADataLakeReport.aspx.cs" Inherits="Ndb8.Web.Admin.AutoGenUSDADataLakeReport" %>

<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<style type="text/css">
    .ndbButton {}
</style>
<ndb8:tabmenu id="TabMenu" title="Data for USDA Data Lake" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header" title="Get Data for USDA Data Lake" runat="server"></ndb8:header>

    <form id="MessageBox" method="post" runat="server">
	<table style="TABLE-LAYOUT: fixed" cellSpacing="2" cellPadding="2" width="412px" align="left" border="0">		
        
        <tr>
            <td colspan ="2">
						<asp:label id="lblCurrentData" runat="server"></asp:label></td>
        </tr>
        
        <tr height ="20px">
        </tr>
		<tr>
			
						<td><asp:button id="ButtonOK" onclick="OK1_Click" runat="server" cssclass="ndbButton" text="Yearly Data" Width="200px"></asp:button></td>		
            
						<td><asp:button id="Button2" onclick="OK2_Click" runat="server" cssclass="ndbButton" text="Monthly Data" Width="200px"></asp:button></td>		
            </tr>
        
		</table>
    <br /><br />
    <asp:panel runat="server">
        <asp:label runat="server" text="" id="msgLabel" style="font-size:14px"></asp:label>
    </asp:panel>
    
 </form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>