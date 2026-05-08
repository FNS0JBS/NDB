<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" ASPCompat="true" Codebehind="CerList.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Cer.CerList" %>
<ndb8:tabmenu id="TabMenu" title="CR List" tabid="10" runat="server"></ndb8:tabmenu>
<ndb8:header id="Header" title="CR List" runat="server"></ndb8:header>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
<form id="frmList" method="post" runat="server">

    <table id="TableReport" cellSpacing="0" cellPadding="0" width="99%" align="left" border="0">
        <tr>
            <td style="width:50%">
                All change requests have been moved to Team Foundation Server (TFS). Please go to the CR/PDCR Summary report to view all requests.
Change requests can be filtered by request type, date of creation, status, owner and etc.
            </td><td style="width:50%"><input class="ndbButton" id="GetReport" title="Go to Report" accessKey="R" onclick="window.open('<%=CRSummaryReportUrl%>')"
							type="button" value="Go to Report">&nbsp;</td>
        </tr>
</table>
    
	<%--<table id="TableList" cellspacing="0" cellpadding="0" width="100%" align="left" border="0">
		<tr>
			<td width="665" align="right" height="14">
				<asp:Button id="btnSummary" runat="server" Text="Get Summary" cssclass="ndbButton" onclick="btnSummary_Click"></asp:Button></td>
            <td></td>
		</tr>
		<tr>
			<td height="10"></td>
		</tr>
		<tr>
			<td width="500"><asp:datagrid id="CerListGrid" runat="server" width="666px" allowpaging="True" backcolor="White"
					bordercolor="#E7E7FF" borderwidth="1px" borderstyle="solid" gridlines="Horizontal" autogeneratecolumns="False" cellpadding="3"
					onitemdatabound="ItemDataBound" onitemcreated="ItemCreated" onpageindexchanged="PageIndexChange" onitemcommand="ItemDelete"
					pagesize="20">
					<AlternatingItemStyle BackColor="#F7F7F7" bordercolor="#E7E7FF" borderwidth="1px" borderstyle="solid"></AlternatingItemStyle>
					<ItemStyle ForeColor="#4A3C8C" BackColor="White" bordercolor="#E7E7FF" borderwidth="1px" borderstyle="solid"></ItemStyle>
					<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699"></HeaderStyle>
					<Columns>
						<asp:TemplateColumn HeaderText="No.">
							<ItemTemplate>
								<asp:Hyperlink id=Hyperlink1 runat="server" Target="_self" Text='<%# DataBinder.Eval(Container,"DataItem.CerId") %>' NavigateUrl='<%# DataBinder.Eval(Container,"DataItem.CerListUpdate") %>'>
								</asp:Hyperlink>
							</ItemTemplate>
						</asp:TemplateColumn>
						<asp:BoundColumn DataField="vSrpControlNumber" HeaderText="Srp No."></asp:BoundColumn>
						<asp:BoundColumn DataField="vName" HeaderText="Creator"></asp:BoundColumn>
						<asp:BoundColumn DataField="vBriefSummary" HeaderText="Problem Description">
							<HeaderStyle Width="2.5in"></HeaderStyle>
						</asp:BoundColumn>
						<asp:BoundColumn DataField="vCerDateString" HeaderText="Date Submitted"></asp:BoundColumn>
						<asp:BoundColumn DataField="vStatus" HeaderText="Status"></asp:BoundColumn>
						<asp:BoundColumn Visible="False" DataField="CerId"></asp:BoundColumn>
						<asp:ButtonColumn Visible="False" Text="Delete" ButtonType="PushButton" HeaderText="Remove" CommandName="Delete"></asp:ButtonColumn>
					</Columns>
					<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
				</asp:datagrid></td>
		</tr>
	</table>--%>
</form>
