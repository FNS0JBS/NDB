<%@ Page language="c#" Codebehind="LowestLevelUpdate.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.LowestLevelUpdate" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Update Lowest Level Data" runat="server" tabid="11"></ndb8:tabmenu>
<ndb8:header id="Header" runat="server"></ndb8:header>
<form id="frmSearch" method="post" runat="server">
	<ndb8:footer id="Footer" runat="server" />
	<table id="TableSearch" style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%"
		align="left" border="0">
			<td>
				<asp:Label id="lblAgency" runat="server" Font-Size="Smaller">Label</asp:Label>
			</td>

		<tr>
			<td>
				<asp:datagrid id="dgData" runat="server" BorderColor="#E7E7FF" BorderStyle="None" BorderWidth="1px"
					GridLines="Horizontal"  AutoGenerateColumns="False" EnableViewState="True"
					CellPadding="3" AllowPaging="True" BackColor="White" PageSize="20" >
					<AlternatingItemStyle BorderColor="#E7E7FF" BackColor="#F7F7F7"></AlternatingItemStyle>
					<ItemStyle ForeColor="#4A3C8C" BackColor="White"></ItemStyle>
					<HeaderStyle Font-Bold="True" ForeColor="#F7F7F7" BackColor="#336699" ></HeaderStyle>
					<PagerStyle ForeColor="#4A3C8C" BackColor="#E7E7FF" Mode="NumericPages"></PagerStyle>
					<Columns>
						<asp:EditCommandColumn EditText="Edit" CancelText= "Cancel" UpdateText="Update" HeaderText="Action" />
						<asp:BoundColumn HeaderText="ID" ReadOnly="True" Visible="false" DataField="ElementId" />
						<asp:BoundColumn HeaderText="Element" ReadOnly="True" DataField="Element" />
						<asp:BoundColumn HeaderText="Program" ReadOnly="True" DataField="ProgramId" />
					</Columns>
				</asp:datagrid>
			</td>
		</tr>
		<tr>
			<td>
				<asp:Label id="lblGrid" runat="server" Font-Size="Smaller">Label</asp:Label>
			</td>
		</tr>
			<tr vAlign="middle" align="center" >
				<td><FONT color="#ff0000" Font-Size="Smaller">*</FONT> Pending Data Process</td>
			</tr>
			<tr vAlign="middle" align="center" >
				<td><FONT color="#ffcc00" Font-Size="Smaller">*</FONT> System Estimate</td>
			</tr>
			<tr vAlign="middle" align="center" >
				<td><FONT color="#009900" Font-Size="Smaller">*</FONT> User Estimate</td>
			</tr>
			<tr vAlign="middle" align="center" >
				<td><FONT color="#0000ff" Font-Size="Smaller">*</FONT> System and User Estimate</td>
			</tr>
	</table>
</form>
