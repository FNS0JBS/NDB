<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Page language="c#" Codebehind="HistorySearch.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Submission.HistorySearch" %>
<ndb8:tabmenu id="TabMenu" title="History" runat="server" focusfield="frmSearch.formList" tabid="5"></ndb8:tabmenu>
<ndb8:header id="Header" title="History" runat="server"></ndb8:header>
<form id="frmSearch" method="post" runat="server">
	<table id="TableSearchCriteria" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<tr>
			<td width="100" height="21">
			</td>
			<td width="585" height="21"></td>
			<td width="20" height="21"></td>
			<td width="*" height="21"></td>
		</tr>
		<TR>
			<TD width="100" height="21"></TD>
			<TD width="585" height="21"></TD>
			<TD width="20" height="21"></TD>
			<TD height="21"></TD>
		</TR>
		<tr>
			<td width="100" height="21"><u>F</u>orm</td>
			<td width="585" height="21"><asp:dropdownlist id="formList" accessKey="F" runat="server" autopostback="True" cssclass="ndbTextBox"
					width="580px" OnSelectedIndexChanged="formList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20" height="21"></td>
			<td width="*" height="21"></td>
		</tr>
		</TR>
		<tr>
			<td width="100" height="22"><u>P</u>rogram</td>
			<td width="585"><asp:dropdownlist id="programList" accessKey="P" runat="server" autopostback="True" cssclass="ndbTextBox"
					width="580px"></asp:dropdownlist></td>
			<td width="20"></td>
			<td width="*"></td>
		</tr>
		<tr>
		<TR>
			<td colSpan="4">
				<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
					align="left" border="0">
					<tr align="left" height="40">
						<td width="245">
							<asp:button id="ButtonSearch" runat="server" cssclass="ndbButton" text="Search" OnClick="ButtonSearch_Click"></asp:button>&nbsp;
							<asp:button id="ButtonCancel" runat="server" cssclass="ndbButton" text="Cancel" Visible="False"></asp:button>
						</td>
					</tr>
					<tr>
						<td width="*"><asp:label id="lblGrid" runat="server"></asp:label>&nbsp;</td>
					</tr>
					<tr height="20">
						<td colSpan="2">&nbsp;<asp:textbox id="txtSortField" runat="server" visible="False"></asp:textbox><asp:textbox id="txtSortOrder" runat="server" visible="False"></asp:textbox></td>
					</tr>
					<tr>
						<td colSpan="2">
							<asp:datagrid id="gridSearch" runat="server" allowsorting="False" onpageindexchanged="PageIndexChange"
								allowpaging="True" enableviewstate="False" autogeneratecolumns="False" onitemcreated="ItemCreated"
								onitemdatabound="ItemDataBound" cellpadding="3" bordercolor="#E7E7FF" borderstyle="None" borderwidth="1px"
								backcolor="White" gridlines="Horizontal">
								<AlternatingItemStyle BackColor="#F7F7F7"></AlternatingItemStyle>
								<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
								<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
								<Columns>
									<asp:BoundColumn Visible="False" DataField="FormId" SortExpression="FormId" HeaderText="Form">
										<ItemStyle Width="50px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn Visible="False" DataField="Version" SortExpression="Version" HeaderText="Version">
										<ItemStyle Width="50px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="Title" SortExpression="Title" HeaderText="Title">
										<ItemStyle Width="200px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="CYMonthStart" SortExpression="CYMonthStart" HeaderText="CYMonthStart">
										<ItemStyle Width="130px"></ItemStyle>
									</asp:BoundColumn>
									<asp:BoundColumn DataField="CYMonthEnd" SortExpression="CYMonthEnd" HeaderText="CYMonthEnd">
										<ItemStyle Width="130px"></ItemStyle>
									</asp:BoundColumn>
									<asp:TemplateColumn>
										<ItemTemplate>
											<asp:hyperlink runat="server" text="Blank Form" navigateurl='<%# "BlankForm/FNS-" + DataBinder.Eval(Container, "DataItem.FormId") + "_" + DataBinder.Eval(Container, "DataItem.Version", "{0}") + ".pdf"%>' id="Hyperlink1" Target="_blank">
											</asp:hyperlink>
										</ItemTemplate>
									</asp:TemplateColumn>
									<asp:BoundColumn></asp:BoundColumn>
									<asp:BoundColumn></asp:BoundColumn>
									<asp:TemplateColumn>
										<ItemTemplate>
											<asp:hyperlink id="Hyperlink2" runat="server" text="Form Instructions" cssClass="gridLink" navigateurl='<%# "FormInstruction/FNS-" + DataBinder.Eval(Container, "DataItem.FormId") + "-" + DataBinder.Eval(Container, "DataItem.Version", "{0}") + "Instructions.htm"%>' Target="_blank">
											</asp:hyperlink>
										</ItemTemplate>
									</asp:TemplateColumn>
								</Columns>
								<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
							</asp:datagrid>
						</td>
					</tr>
				</table>
			</td>
		</TR>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
