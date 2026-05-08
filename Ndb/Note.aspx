<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="Note.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.Note" %>
<style type="text/css">
    #Table1
    {
        width: 321px;
    }
    #Table2
    {
        width: 429px;
        height: 25px;
    }
</style>
<ndb8:tabmenu id="TabMenu" title="Note" runat="server"></ndb8:tabmenu><ndb8:header id="Header" runat="server"></ndb8:header>
<form id="frmNdb" method="post" runat="server">
	<!--
  <table id="TableSignIn" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px" cellspacing="0" cellpadding="0" align="left" width="100%" border="1">
  -->
	<table id="TableSignIn" cellPadding="0" width="95%" align="left" border="0">
		<tr>
			<td width="489">
			 <table id="Table1">	
					   

                        <tr>
                        <td>
						<asp:label id="lblCurrentData" runat="server"></asp:label></td>
                        </tr>
                         <tr>
					    <td>
						<asp:label id="lblLastUpdate" runat="server"></asp:label>
						<%= Note3 %></td>
                        </tr>
					     <tr>
                        <td>
                        <asp:label id="lblNextUpdate" runat="server" visible="false"></asp:label></td>
						</tr>
			</table>		    

                </td>
		
			<td width="489">
            <table id="Table2" >
           <tr>
                        <td>
            <asp:label id="lblGateNote" runat="server" ForeColor="Black" BorderColor="Black" BorderStyle="Solid"
					BorderWidth="1px" Height="50px" Width="430px" style ="display: block"></asp:label>
                    </td>
                        </tr>
                    </table></td>
			<!--
			<asp:label id="lblRelease" text="<h3>Release Note</h3>" ForeColor="DarkBlue" runat="server"></asp:label>
			<br>
			<ul>
				<li>
					<asp:label id="lblReleaseNote" runat="server"></asp:label>
				<li>			
					<asp:label id="lblReleaseNoteUpdate" runat="server"></asp:label>
			<ul>--> 
			</tr>		
		<tr>
			<td width="490">&nbsp;</td>
		</tr>
		<tr>
			<td width="490">
				<table id="TableHighlights" cellPadding="0" width="320" align="left" border="0">
					<tr>
						<td>&nbsp;</td>
					</tr>
					<tr>
						<td>
							<table>
								<tr>
									<td height="22">&nbsp;</td>
									<td>&nbsp;&nbsp;</td>
									<td>&nbsp;</td>
								</tr>
							</table>
						</td>
					</tr>
					<tr>
						<td>&nbsp;</td>
					</tr>
					<tr>
						<td>
							<div><%= monthLink %></div>
						</td>
					</tr>
				</table>
			</td>
			<td vAlign="top">
				<table id="TableReleaseNotes" cellPadding="0" align="left" border="0" valign="top">
					<tr>
						<td><asp:label id="lblReleaseNotes1" runat="server" ForeColor="DarkBlue" text=""></asp:label></td>
					</tr>
					<tr height="2">
						<td></td>
					</tr>
					<tr>
						<td><asp:label id="lblReleaseNotes2" runat="server" text=""></asp:label></td>
					</tr>
				</table>
			</td>
		</tr>
	</table>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
