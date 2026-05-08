<%@ Page language="c#" Codebehind="LowestLevelSelection.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Ndb.LowestLevelSelection" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>

<ndb8:tabmenu id="TabMenu" title="Update Lowest Level Data" runat="server" tabid="11"></ndb8:tabmenu>
<ndb8:header id="Header" title="Update Lowest Level Data" runat="server"></ndb8:header>

<link href="../stylesheets/default.css" type="text/css" rel="stylesheet">
<link href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
<script src="../scripts/tabpane.js" type="text/javascript"></script>
<script src="../scripts/treeview.js" type="text/javascript"></script>
<script type="text/javascript">


function getReport() {

	var t = ""; l = ""; e = "";
	var msg = "";
	if (locationGroup.minNumber > 0 && (locationGroup.criterias == null || locationGroup.criterias.length < locationGroup.minNumber)) 
		msg += 'Location: Require at least ' + locationGroup.minNumber + ' Location Criteria.   \n';
	if (timeGroup.minNumber > 0 && (timeGroup.criterias == null || timeGroup.criterias.length < timeGroup.minNumber))
		msg += 'Time: Require at least ' + timeGroup.minNumber + ' Time Criteria.   \n';
	if (elementGroup.minNumber > 0 && (elementGroup.criterias == null || elementGroup.criterias.length < elementGroup.minNumber)) 
		msg += 'Element: Require at least ' + elementGroup.minNumber + ' Element Criteria.   \n';

	if (msg.length > 0) {
		alert(msg); return false;
	}
	
	if (timeGroup.criterias != null) {
		for (var i = 0; i < timeGroup.criterias.length; i++) {
			t += timeGroup.criterias[i].id + ",";
		}
		document.getElementById("txtTime").value = t;
	}

	if (locationGroup.criterias != null) {
		for (var i = 0; i < locationGroup.criterias.length; i++) {
			l += locationGroup.criterias[i].id + ",";
		}
		document.getElementById("txtLocation").value = l;
	}
	
	if (elementGroup.criterias != null) {
		for (var i = 0; i < elementGroup.criterias.length; i++) {
			e += elementGroup.criterias[i].id + ",";
		}
		document.getElementById("txtElement").value = e;
	}
	
	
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
		<tr valign="top" align="right" height="40">
			<td colspan="3"><input class="ndbButton" id="GetReport" title="Get Data" accesskey="R" onclick="getReport();"
					type="button" value="Get Data">&nbsp;
			</td>
		</tr>
		<tr>
			<td></td>
		</tr>
		<tr>
			<td>
				<div class="tabPane" id="tabPane"><%= locationTab %><%= timeTab %><%= elementTab %></div>
			</td>
			<td></td>
			<td valign="top">
				<%= locationHead %>
				<%= timeHead %>
				<%= elementHead %>
			</td>
		</tr>
	</table>
	<input type="hidden" id="txtTime" name="txtTime"> <input type="hidden" id="txtLocation" name="txtLocation">
	<input type="hidden" id="txtElement" name="txtElement" value="123E"> <iframe id="iFrameTree" style="VISIBILITY: hidden" frameborder="0">
	</iframe>
	<script type="text/javascript">
<%= locationTree %><%= timeTree %><%= elementTree %><%= elementFormTree %>
setupAllTabs();
<%= locationGroup %><%= timeGroup %><%= elementGroup %>
	</script>
	<div id="definition"></div>
	<script type="text/javascript">
Xoffset = 50;
Yoffset = 220;
var skn
var ns6 = document.getElementById&&!document.all
skn = document.getElementById("definition").style
skn.visibility = "visible"
skn.display = "none"
//document.onmousemove = get_mouse;

function popup(msg) {
//var content="<table width=250 border='1px' bordercolor=black cellpadding=2 cellspacing=0 bgcolor=#FFFF99><td>" + msg + "</font></td></table>";
//document.getElementById("definition").innerHTML = content;
//skn.display = ''
}

function get_mouse(e){
var x = (ns6) ? e.pageX : event.x + document.body.scrollLeft;
skn.left = x + Xoffset;
var y=(ns6) ? e.pageY : event.y + document.body.scrollTop;
//skn.top = y + Yoffset;
skn.top = document.body.scrollTop+Yoffset;
//window.status = (y + Yoffset);
}

function kill(){
skn.display = "none"
}

function showDefinition(ElementId){
	var newwin = window.open("", "openpage", "resizable=no, scrollbars=yes, width=350,height=400");
	newwin.location = "../Ndb/ElementDefinition.aspx?ElementId=" + ElementId;
	newwin.focus();
}


function removeAllCriteria(criteriaGroup){
	criteriaGroup.criterias.length = 0;
	criteriaGroup.draw();
	document.getElementById("imgElement").src = "../images/buttonUnCheck.gif";
}

	</script>
</form>
<ndb8:footer id="Footer" runat="server"></ndb8:footer>
