<%@ Page language="c#" Codebehind="LogInfo.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.LogInfo" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Log Information" runat="server" tabid="11"></ndb8:tabmenu>
<ndb8:header id="Header" title="Log Information" runat="server"></ndb8:header>
<form id="frmLogInfo" method="post" runat="server">
	<table id="TableLogInfo" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<TR>
			<td colSpan="5">
				<table id="TableLog" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
					align="left" border="0">
					<tr>
						<td><asp:label id="lblGrid" runat="server"></asp:label>&nbsp;</td>
					</tr>
					<tr>
						<td colSpan="2">
							<asp:datagrid id="gridLogInfo" runat="server" allowsorting="False" allowpaging="True" onpageindexchanged="PageIndexChange"
								enableviewstate="False" autogeneratecolumns="False" onitemdatabound="ItemDataBound" cellpadding="3"
								bordercolor="#E7E7FF" autoevent="True" borderstyle="None" borderwidth="1px" backcolor="White"
								gridlines="Horizontal">
								<alternatingitemstyle backcolor="#F7F7F7"></alternatingitemstyle>
								<itemstyle forecolor="#4A3C8C" backcolor="White"></itemstyle>
								<headerstyle font-bold="True" forecolor="#F7F7F7" backcolor="#336699"></headerstyle>
								<columns>
									<asp:boundcolumn datafield="JournalId" sortexpression="JournalId" headertext="Journal Id">
										<itemstyle width="70px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="JobId" sortexpression="JobId" headertext="Job Id">
										<itemstyle width="70px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="UpdateDateTime" sortexpression="UpdateDateTime" headertext="UpdateDateTime">
										<itemstyle width="130"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="Type" sortexpression="Type" headertext="Type">
										<itemstyle width="50px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="LogText" sortexpression="LogText" headertext="Log Info.">
										<itemstyle width="400px"></itemstyle>
									</asp:boundcolumn>
								</columns>
								<pagerstyle forecolor="#4A3C8C" backcolor="#E7E7FF" mode="NumericPages"></pagerstyle>
							</asp:datagrid>
						</td>
					</tr>
					<tr align="left" height="40">
						<td>
							<asp:button id="ButtonOk" runat="server" cssclass="ndbButton" text="Back" OnClick="Ok_Click"></asp:button>
						</td>
					</tr>
				</table>
			</td>
		</TR>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
