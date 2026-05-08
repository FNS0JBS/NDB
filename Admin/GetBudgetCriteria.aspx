<%@ Page language="c#" Codebehind="GetBudgetCriteria.aspx.cs" AutoEventWireup="True" Inherits="Ndb8.Web.Admin.GetBudgetCriteria" %>
<%@ Register TagPrefix="Ndb8" TagName="Footer" Src="../Footer.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="Header" Src="../Header.ascx" %>
<%@ Register TagPrefix="Ndb8" TagName="TabMenu" Src="../TabMenu.ascx" %>
<LINK href="../stylesheets/default.css" type="text/css" rel="stylesheet">
	<LINK href="../stylesheets/tabpane.css" type="text/css" rel="stylesheet">
		<ndb8:tabmenu id="TabMenu" title="Budget Update" runat="server" tabid="11"></ndb8:tabmenu>
		<ndb8:header id="Header" title="Budget Update" runat="server"></ndb8:header>
		<script src="../scripts/tabpane.js" type="text/javascript"></script>
		<script src="../scripts/treeview.js" type="text/javascript"></script>
		<script type="text/javascript">
function getReport() {

	var t = ""; l = ""; e = ""; ed = "";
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
			ed += elementGroup.criterias[i].name + ",";
		}
		document.getElementById("txtElement").value = e;
		document.getElementById("txtElementDesc").value = ed;
	}
	
	document.forms["frmBudget"].submit();
}
		</script>
		<form id="frmBudget" method="post" runat="server">
			<table id="TableBudget" cellSpacing="0" cellPadding="0" width="99%" align="left" border="0">
				<colgroup>
					<col width="49%">
						<col width="2%">
							<col width="49%">
				</colgroup>
                <tr height ="20px">
                </tr>
				<tr vAlign="top" height="40">
					<td colSpan="2" align="left"><asp:label id="lblFromTime" runat="server">Change From Time:</asp:label>
						<asp:dropdownlist id="ddlFromTime" runat="server" Width="52px" CssClass="ndbTextBox"></asp:dropdownlist></td>
					<td colSpan="1" align="right"><input class="ndbButton" id="GetData" title="Get Data" accessKey="D" onclick="getReport();"
							type="button" value="Get Data" name="GetData"></td>
				</tr>
				<tr vAlign="top">
					<td height="25">
						<div class="tabPane" id="tabPane"><%= locationTab %><%= timeTab %><%= elementTab %></div>
					</td>
					<td height="25"></td>
					<td height="25"><%= locationHead %><%= timeHead %><%= elementHead %></td>
				</tr>
				<tr vAlign="middle" align="left" height="40">
					<td></td>
				</tr>
			</table>
			&nbsp;&nbsp;&nbsp;<INPUT id="txtTime" type="hidden" name="txtTime"><INPUT id="txtLocation" type="hidden" name="txtLocation"><INPUT id="txtElement" type="hidden" name="txtElement"><input id="txtElementDesc" type="hidden" name="txtElementDesc">
			<IFRAME id="iFrameTree" style="VISIBILITY: hidden" frameBorder="0"></IFRAME>
			<SCRIPT type="text/javascript">
	<%= locationTree %><%= timeTree %><%= elementTree %><%= elementFormTree %>
	setupAllTabs();
	<%= locationGroup %><%= timeGroup %><%= elementGroup %>
			</SCRIPT>
			<DIV id="definition"></DIV>
			<SCRIPT type="text/javascript">
Xoffset = 50;
Yoffset = 220;
var skn
var ns6 = document.getElementById&&!document.all
skn = document.getElementById("definition").style
skn.visibility = "visible"
skn.display = "none"
//document.onmousemove = get_mouse;

function popup(msg) {
    var content = "<table width=250 border='1px' bordercolor=black cellpadding=2 cellspacing=0 bgcolor=#FFFF99><td>" + msg + "</font></td></table>";
    if (msg.length>0)
        document.getElementById("definition").innerHTML = content;
    skn.display = ''
}

function get_mouse(e){
var x = (ns6) ? e.pageX : event.x + document.body.scrollLeft;
skn.left = x + Xoffset;
var y=(ns6) ? e.pageY : event.y + document.body.scrollTop;
skn.top = document.body.scrollTop+Yoffset;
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

			</SCRIPT>
		</form>
		<ndb8:footer id="Footer" runat="server"></ndb8:footer>
