<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="JobStatus.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.JobStatus" %>
<ndb8:tabmenu id="TabMenu" title="Job Status" tabid="11" runat="server"></ndb8:tabmenu><ndb8:header id="Header" title="Job Status" runat="server"></ndb8:header>
<form id="JobStatus" method="post" runat="server">
	<table id="TableJobStatus" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0"
		align="left" border="0">
        <tr height="20"></tr>
		<tr>
			<td colSpan="5">
				<table id="TableLog" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
					align="left" border="0">
					<TBODY>
						<tr height="20">
							<td><asp:label id="lblGrid" runat="server"></asp:label></td>
							<td><asp:textbox id="txtSortField" runat="server" visible="False"></asp:textbox><asp:textbox id="txtSortOrder" runat="server" visible="False"></asp:textbox></td>
						</tr>
						<tr>
							<td width ="80%">
								<asp:datagrid id="gridJobStatus" runat="server" gridlines="Horizontal" backcolor="White" borderwidth="1px"
									borderstyle="Solid" bordercolor="#E7E7FF" onsortcommand="SortCommand" onpageindexchanged="PageIndexChange"
									cellpadding="3" onitemdatabound="ItemDataBound" onitemcreated="ItemCreated" autogeneratecolumns="False"
									enableviewstate="False" allowpaging="True" allowsorting="True">
									<alternatingitemstyle backcolor="#F7F7F7" bordercolor="#E7E7FF" borderwidth="1px" borderstyle="solid"></alternatingitemstyle>
									<itemstyle forecolor="#4A3C8C" backcolor="White" bordercolor="#E7E7FF" borderwidth="1px" borderstyle="solid"></itemstyle>
									<headerstyle font-bold="True" forecolor="#F7F7F7" backcolor="#336699"></headerstyle>
									<columns>
										<asp:boundcolumn datafield="JobId" sortexpression="JobId" headertext="Job Id">
											<itemstyle width="50px"></itemstyle>
										</asp:boundcolumn>
										<asp:boundcolumn datafield="ReferenceId" headertext="Reference Id">
											<itemstyle width="50px"></itemstyle>
										</asp:boundcolumn>
										<asp:boundcolumn datafield="Description" headertext="Job Name">
											<itemstyle width="300px"></itemstyle>
										</asp:boundcolumn>
										<asp:boundcolumn datafield="Status" headertext="Status">
											<itemstyle width="50px"></itemstyle>
										</asp:boundcolumn>
										<asp:boundcolumn datafield="UpdateDateTime" headertext="UpdateDateTime">
											<itemstyle width="150px"></itemstyle>
										</asp:boundcolumn>
										<asp:templatecolumn ItemStyle-Width="50px">
											<itemtemplate>
												<asp:hyperlink width="50px" runat="server" text="Log Info" navigateurl='<%# "LogInfo.aspx?jobId=" + DataBinder.Eval(Container,   "DataItem.JobId", "{0}")%>' id="Hyperlink1" cssClass="gridLink">
												</asp:hyperlink>
											</itemtemplate>
										</asp:templatecolumn>
									</columns>
									<pagerstyle forecolor="#4A3C8C" backcolor="#E7E7FF" mode="NumericPages"></pagerstyle>
								</asp:datagrid>
							</td>
						</tr>
						<tr>
							<td><br>
							</td>
						</tr>
						<tr>
							<td><asp:button id="ButtonClose" onclick="ButtonClose_Click" runat="server" cssclass="ndbButton"
									text="Close"></asp:button>
							</td>
						</tr>
				</TALE>
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer></TD></TR></TBODY></TABLE>
