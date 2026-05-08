<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="UnitInfo.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Agency.UnitInfo" %>
<ndb8:tabmenu id="TabMenu" title="Properties" tabid="5" runat="server"></ndb8:tabmenu><ndb8:header id="Header" title="Properties" runat="server"></ndb8:header>
<form id="AgencySearch" method="post" runat="server">
	<table id="TableAgency" style="TABLE-LAYOUT: fixed; LEFT: 5px; POSITION: absolute; TOP: 135px"
		cellSpacing="0" cellPadding="0" width="100%" align="left" border="0">
		<tr>
			<td width="167" colSpan="1" height="22">
				<table height="0">
					<tr>
						<TD><asp:radiobutton id="RadioFSP" runat="server" AutoPostBack="True" OnCheckedChanged="OnCheckedChanged"
								Text="SNAP" GroupName="RdGroup"></asp:radiobutton></TD>
						<TD><asp:radiobutton id="RadioSNP" runat="server" AutoPostBack="True" OnCheckedChanged="OnCheckedChanged"
								Text="SNP" GroupName="RdGroup"></asp:radiobutton></TD>
						<TD><asp:radiobutton id="RadioALL" runat="server" AutoPostBack="True" OnCheckedChanged="OnCheckedChanged"
								Text="Both" GroupName="RdGroup"></asp:radiobutton></TD>
					</tr>
				</table>
			</td>
			<td width="374" height="22"></td>
			<td width="20" height="22"></td>
			<td width="*" height="22"></td>
		</tr>
		<tr>
			<td colSpan="4" height="2"></td>
		</tr>
		<tr>
			<td width="167" height="8"></td>
			<td width="374" height="8"></td>
			<td width="20" height="8"></td>
			<td width="*" height="8"></td>
		</tr>
		<tr>
			<td width="167" height="22"><u>S</u>tate</td>
			<td width="374"><asp:dropdownlist id="stateList" accessKey="S" runat="server" width="280px" cssclass="ndbTextBox"
					autopostback="True" onselectedindexchanged="stateList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20"></td>
			<td width="*"></td>
		</tr>
		<tr>
			<td width="167" height="23"><u>P</u>rogram</td>
			<td width="374" height="23"><asp:dropdownlist id="programList" accessKey="P" runat="server" width="280px" cssclass="ndbTextBox"
					autopostback="True" Height="31px" onselectedindexchanged="programList_SelectedIndexChanged"></asp:dropdownlist></td>
			<td width="20" height="23"></td>
			<td height="23"></td>
		</tr>
		<tr>
			<td width="167" height="22"><u>A</u>gency Code</td>
			<td width="374"><asp:dropdownlist id="agencyList" accessKey="A" runat="server" width="280px" cssclass="ndbTextBox" onselectedindexchanged="agencyList_SelectedIndexChanged"
					autopostback="True"></asp:dropdownlist></td>
			<td width="20"></td>
			<td></td>
		</tr>
		<tr>
			<td colSpan="4"></td>
		</tr>
		<TR>
			<td colSpan="4">
				<table style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%" align="left"
					border="0">
					<tr align="left" height="40">
						<td width="134" height="42"><asp:button id="ButtonSearch" runat="server" cssclass="ndbButton" text="Search" onclick="ButtonSearch_Click"></asp:button></td>
						<td></td>
					</tr>
					<tr>
						<td width="150"><asp:label id="lblGrid" runat="server" visible="true"></asp:label>&nbsp;</td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrAgencyType" runat="server" Text="Agency Type:"></asp:literal></td>
						<td><asp:label id="lblAgencyType" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrParent" runat="server" Text="Parent:"></asp:literal></td>
						<td><asp:label id="lblParent" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrPhone" runat="server" Text="Phone:"></asp:literal></td>
						<td><asp:label id="lblPhone" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td vAlign="top" width="134"><asp:literal id="ltrAgencyName" runat="server" Text="Agency Name:"></asp:literal></td>
						<td><asp:label id="lblAgencyName" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrAddress" runat="server" Text="Address:"></asp:literal></td>
						<td><asp:label id="lblAddress" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrCity" runat="server" Text="City:"></asp:literal></td>
						<td><asp:label id="lblCity" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrState" runat="server" Text="State:"></asp:literal></td>
						<td><asp:label id="lblState" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrZip" runat="server" Text="Zip Code:"></asp:literal></td>
						<td><asp:label id="lblZip" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td colSpan="2"><BR>
						</td>
					</tr>
					<tr>
						<td width="134"><asp:literal id="ltrProgramDate" runat="server" Text="Program Date:"></asp:literal></td>
						<td><asp:label id="lblProgramDate" runat="server"></asp:label></td>
					</tr>
					<tr>
						<td colSpan="2"><BR>
						</td>
					</tr>
					<tr>
						<td colSpan="2"><asp:datagrid id="gridForm" runat="server" gridlines="Horizontal" backcolor="White" borderwidth="1px"
								borderstyle="None" bordercolor="#E7E7FF" cellpadding="3" onitemdatabound="ItemDataBound" autogeneratecolumns="False"
								allowpaging="True" onpageindexchanged="PageIndexChange" allowsorting="False">
								<alternatingitemstyle backcolor="#F7F7F7"></alternatingitemstyle>
								<itemstyle forecolor="#4A3C8C" backcolor="White"></itemstyle>
								<headerstyle font-bold="True" forecolor="#F7F7F7" backcolor="#336699"></headerstyle>
								<columns>
									<asp:boundcolumn datafield="FormId" headertext="Form">
										<itemstyle width="80px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="CYMonthStart" headertext="CYMonthStart">
										<itemstyle width="100px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="CYMonthEnd" headertext="CYMonthEnd">
										<itemstyle width="100px"></itemstyle>
									</asp:boundcolumn>
									<asp:boundcolumn datafield="FrequencyId" headertext="Frequency">
										<itemstyle width="80px"></itemstyle>
									</asp:boundcolumn>
								</columns>
								<pagerstyle forecolor="#4A3C8C" backcolor="#E7E7FF" mode="NumericPages"></pagerstyle>
							</asp:datagrid></td>
					</tr>
				</table>
			</td>
		</TR>
	</table>
</form>
<P><ndb8:footer id="Footer" runat="server"></ndb8:footer></P>
<P>&nbsp;</P>
<P>&nbsp;</P>
<P>&nbsp;</P>
<P>&nbsp;</P>
<P>&nbsp;</P>
