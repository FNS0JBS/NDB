<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="UpdateCensusData.aspx.cs" Inherits="Ndb8.Web.Admin.UpdateCensusData" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu1" title="Update Census Data" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header1" title="Update Census Data" runat="server"></ndb8:header>
<form id="MessageBox" method="post" runat="server">
	<table style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">		
		<tr>
			
						<td><asp:button id="ButtonOK" onclick="OK_Click" runat="server" cssclass="ndbButton" text="Update"></asp:button></td>		
            
		</table>
    <br /><br />
    <asp:panel runat="server">
        <asp:label runat="server" text="" id="msgLabel" style="font-size:14px"></asp:label>
    </asp:panel>
    
 </form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
