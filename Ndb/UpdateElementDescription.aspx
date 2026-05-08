<%@ Page language="c#" Codebehind="UpdateElementDescription.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.UpdateElementDescription" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>

<ndb8:tabmenu id="TabMenu" title="Update Element Description" runat="server" tabid="11"></ndb8:tabmenu>
<ndb8:header id="Header" title="Update Element Description" runat="server"></ndb8:header>

<link href="../stylesheets/default.css" type="text/css" rel="stylesheet">
<link href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
<script src="../scripts/tabpane.js" type="text/javascript"></script>
<script src="../scripts/treeview.js" type="text/javascript"></script>
<script type="text/javascript">


function getReport() {

	var e = "";
	var msg = "";
	if (elementGroup.minNumber > 0 && (elementGroup.criterias == null || elementGroup.criterias.length < elementGroup.minNumber)) 
		msg += 'Element: Require at least ' + elementGroup.minNumber + ' Element Criteria.   \n';

	if (msg.length > 0) {
		alert(msg); return false;
	}
	
	if (elementGroup.criterias != null) 
		document.getElementById("txtElement").value = elementGroup.criterias[0].id; 
	
	document.forms["frmReport"].submit();
}

</script>
<form id="frmReport" method="post" runat="server">
	<table id="TableReport" cellspacing="0" cellpadding="0" width="99%" align="left" border="0">
		<colgroup>
			<col width="49%">
			<col width="2%">
			<col width="49%">
		</colgroup>
		<tr valign="top" align="left" height="40">
			<td colspan="3">
			</td>
		</tr>
		<tr>
			<td valign="top">
				<div class="tabPane" id="tabPane"><%= elementTab %></div>
			</td>
			<td></td>
			<td valign="top">
				
				 <%= elementHead %>
				 <iframe id="iFrameDefinition"  WIDTH="100%" HEIGHT="400px" ALIGN=TOP frameborder="0" scrolling="no"></iframe>
				
			</td>
		</tr>
	</table>
	<input type="hidden" id="txtElement" name="txtElement" value="">
	<iframe id="iFrameTree" style="VISIBILITY: hidden" frameborder="0"></iframe>

	<script type="text/javascript">
<%= elementTree %>
setupAllTabs();
<%= elementGroup %>
	</script>
	<div id="definition"></div>
	<script type="text/javascript">
	
function treeDeifinition_RemoveCriteria(){
		document.getElementById("iFrameDefinition").src = "";
}

function clearCriteria(){
	elementGroup.criterias.length--;
	elementGroup.draw();

}


function showDefinition(ElementId){
	var newwin = window.open("", "openpage", "resizable=no, scrollbars=yes, width=350,height=400");
	newwin.location = "ElementDefinition.aspx?ElementId=" + ElementId;
	newwin.focus();
}
	</script>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
