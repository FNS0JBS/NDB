<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Page language="c#" Codebehind="Glossary.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Help.Glossary" %>
<ndb8:tabmenu id="TabMenu" title="Home" runat="server" tabid="13"></ndb8:tabmenu>
<ndb8:header id="Header" title="Glossary" runat="server"></ndb8:header>
<form id="frm" method="post" runat="server">
	<table id="Table" style="TABLE-LAYOUT:fixed; LEFT:5px; POSITION:absolute; TOP:135px" cellspacing="0"
		cellpadding="0" align="left" width="100%" border="0">
		<tr>
			<td></td>
		</tr>
	</table>
</form>

<script type="text/javascript">
	var newwindow = '';

function popitup(url)
{
	if (!newwindow.closed &&  newwindow.location)
	{
		newwindow.location.href = url;
	}
	else
	{
		newwindow=window.open(url,'name');
		if (!newwindow.opener) newwindow.opener = self;
	}
	if (window.focus) {newwindow.focus()}
	return false;
}
	
		popitup('./HelpFile/NDB 8.2 Glossary.htm');


</script>

<ndb8:footer id="Footer" runat="server"></ndb8:footer>
