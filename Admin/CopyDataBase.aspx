<%@ Page language="c#" Codebehind="CopyDataBase.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.CopyDataBase" aspcompat=true%>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<ndb8:tabmenu id="TabMenu" title="Confirmation" runat="server" tabid="11"></ndb8:tabmenu><ndb8:header id="Header" title="Confirmation" runat="server"></ndb8:header>
<form id="MessageBox" method="post" runat="server">
	<table style="TABLE-LAYOUT: fixed" cellSpacing="0" cellPadding="0" width="100%" align="left"
		border="0">
		<tr height ="20px"></tr>
        <tr>
			<td width="*"><asp:label id="lblTxt" runat="server"></asp:label>&nbsp;
			</td>
		</tr>
		<tr>
			<td>
				<table>
					<tr align="left" height="40">
						<td><asp:button id="ButtonOK" onclick="OK_Click" runat="server" cssclass="ndbButton" text="OK"></asp:button></td>
						<td>&nbsp;&nbsp;&nbsp;&nbsp;</td>
						<td><asp:button id="ButtonNo" onclick="No_Click" runat="server" cssclass="ndbButton" text="Cancel"></asp:button></td>
					</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td>
				<table>
					<tr>
						<td><asp:datagrid id="gridForm" runat="server" gridlines="Horizontal" backcolor="White" borderwidth="1px"
								borderstyle="None" bordercolor="#E7E7FF" cellpadding="3" onitemdatabound="ItemDataBound" autogeneratecolumns="False"
								enableviewstate="False" allowpaging="True" onpageindexchanged="PageIndexChange"><ALTERNATINGITEMSTYLE BackColor="#F7F7F7"></ALTERNATINGITEMSTYLE>
								<ITEMSTYLE BackColor="White" ForeColor="#4A3C8C"></ITEMSTYLE>
								<HEADERSTYLE BackColor="#336699" ForeColor="#F7F7F7" Font-Bold="True"></HEADERSTYLE>
								<COLUMNS>
									<ASP:BOUNDCOLUMN HeaderText="ElementId" DataField="ElementId"></ASP:BOUNDCOLUMN>
									<ASP:BOUNDCOLUMN HeaderText="AgencyId" DataField="AgencyId">
										<ITEMSTYLE Width="100px"></ITEMSTYLE>
									</ASP:BOUNDCOLUMN>
									<ASP:BOUNDCOLUMN HeaderText="ProgramId" DataField="ProgramId">
										<ITEMSTYLE Width="100px"></ITEMSTYLE>
									</ASP:BOUNDCOLUMN>
									<ASP:BOUNDCOLUMN HeaderText="CYMonth" DataField="CYMonth">
										<ITEMSTYLE Width="80px"></ITEMSTYLE>
									</ASP:BOUNDCOLUMN>
									<ASP:BOUNDCOLUMN HeaderText="CellValue" DataField="CellValue" DataFormatString="{0:N2}">
										<ITEMSTYLE Width="100px"></ITEMSTYLE>
									</ASP:BOUNDCOLUMN>
								</COLUMNS>
								<PAGERSTYLE BackColor="#E7E7FF" ForeColor="#4A3C8C" Mode="NumericPages"></PAGERSTYLE>
							</asp:datagrid></td>
					</tr>
				</table>
			</td>
		</tr>
        
 <tr>
	 <td>
		 <table>  
                <tr align="left">
                                <td>
                                    <asp:Calendar ID="Calendar1" runat="server" visible="False" ShowNextPrevMonth ="False" BackColor="White" BorderColor="Black" 
                                    BorderStyle="Solid" CellSpacing="1" Font-Names="Verdana" Font-Size="9pt" 
                                    ForeColor="Black" Height="250px" NextPrevFormat="ShortMonth" Width="330px">
                                    <DayHeaderStyle Font-Bold="True" Font-Size="8pt" ForeColor="#333333" Height="8pt" />
                                    <DayStyle BackColor="#CCCCCC" />
                                    <NextPrevStyle Font-Bold="True" Font-Size="8pt" ForeColor="White" />
                                    <OtherMonthDayStyle ForeColor="#999999" />
                                    <SelectedDayStyle BackColor="#333399" ForeColor="White" />
                                    <TitleStyle BackColor="#333399" BorderStyle="Solid" Font-Bold="True" Font-Size="12pt" ForeColor="White" Height="12pt" />
                                    <TodayDayStyle BackColor="#999999" ForeColor="White" />
                                    </asp:Calendar>
                                </td> 
                                <td>
                                    <asp:Calendar ID="Calendar2" runat="server" visible="False" OnSelectionChanged="Selection_Change" BackColor="White" BorderColor="Black" 
                                    BorderStyle="Solid" CellSpacing="1" Font-Names="Verdana" Font-Size="9pt" 
                                    ForeColor="Black" Height="250px" NextPrevFormat="ShortMonth" Width="330px"  >
                                    <DayHeaderStyle Font-Bold="True" Font-Size="8pt" ForeColor="#333333" Height="8pt" />
                                    <DayStyle BackColor="#CCCCCC" /> <NextPrevStyle Font-Bold="True" Font-Size="8pt" ForeColor="White" />
                                    <OtherMonthDayStyle ForeColor="#999999" />
                                    <SelectedDayStyle BackColor="#333399" ForeColor="White"> </SelectedDayStyle> 
                                    <TitleStyle BackColor="#333399" BorderStyle="Solid" Font-Bold="True" Font-Size="12pt" ForeColor="White" Height="12pt" />
                                    <TodayDayStyle BackColor="#999999" ForeColor="White" />
                                    </asp:Calendar>
                                  </td>  
                </tr>
     	</table>
	</td>
</tr>
	
    <asp:label id="lblToDo" runat="server" visible="False"></asp:label><asp:label id="lblGateAction" runat="server" visible="False"></asp:label><asp:label id="lblOpenGate" runat="server" visible="False"></asp:label>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>


</form>


