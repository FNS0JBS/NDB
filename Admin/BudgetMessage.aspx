<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Page language="c#" Codebehind="BudgetMessage.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.BudgetMessage" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<Ndb8:TabMenu id="TabMenu" title="Budget Update" tabid="11" runat="server"></Ndb8:TabMenu>
	<Ndb8:Header id="Header" title="Budget Update" runat="server"></Ndb8:Header>
	<form id="Form1" method="post" runat="server">
		<TABLE id="Table1" cellSpacing="1" cellPadding="1" width="612" border="0" height="22">
			<TR>
				<TD align="center"">
					<asp:Label id="lblMessage" runat="server"></asp:Label></TD>
			</TR>
		</TABLE>
	</form>
	<Ndb8:Footer id="Footer" runat="server"></Ndb8:Footer>
