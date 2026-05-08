// JavaScript Document

var typeRoot = 1;
var typeFolder = 2;
var typeFile = 4;

var stateClose = 0;
var stateExpand = 1;
var stateOpen = 2;
var stateSelect = 4;
var stateNew = 128;

var nodeId = 1;
var activeTree;

var ICONPATH = '../images/'

var lineLast = "<img src='" + ICONPATH + "treeLineLast.gif' width=19 height=16 border=noborder>";
var lineLastOpen = "<img src='" + ICONPATH + "treeLineLastOpen.gif' width=19 height=16 border=noborder>";
var lineLastClose = "<img src='" + ICONPATH + "treeLineLastClose.gif' width=19 height=16 border=noborder>";
var lineBlank = "<img src='" + ICONPATH + "treeBlank.gif' width=19 height=16 border=noborder>";
var lineNode = "<img src='" + ICONPATH + "treeLineNode.gif' width=19 height=16 border=noborder>";
var lineNodeOpen = "<img src='" + ICONPATH + "treeLineNodeOpen.gif' width=19 height=16 border=noborder>";
var lineNodeClose = "<img src='" + ICONPATH + "treeLineNodeClose.gif' width=19 height=16 border=noborder>";
var lineVert = "<img src='" + ICONPATH + "treeLineVert.gif' width=19 height=16 border=noborder>";
var folderOpen = "<img src='" + ICONPATH + "treeFolderOpen.gif' width=19 height=16 border=noborder>";
var folderClose = "<img src='" + ICONPATH + "treeFolderClose.gif' width=19 height=16 border=noborder>";
var folderRoot = "<img src='" + ICONPATH + "treeFolderRoot.gif' width=19 height=16 border=noborder>";
var docFile = "<img src='" + ICONPATH + "treeDocFile.gif' width=19 height=16 border=noborder>";
var buttonQuestion = "<img src='" + ICONPATH + "buttonQuestion.gif' width=11 height=10 border=0>";

var toBeConfirmed = "<img src='" + ICONPATH + "buttonQuestion.gif' width=11 height=10 border=0>";
var toBeReviewed = "<img src='" + ICONPATH + "buttonDelete.gif' width=11 height=10 border=0>";
var complete = "<img src='" + ICONPATH + "buttonCheck.gif' width=11 height=10 border=0>";
var tt = "";
var td = false;
var ee = false;
var tr = false;

preloadIcons();

function preloadIcons() {
	var auxImg
	auxImg = new Image();
	auxImg.src = ICONPATH + "treeLineVert.gif";
	auxImg.src = ICONPATH + "treeLineLastOpen.gif";
	auxImg.src = ICONPATH + "treeLineNodeOpen.gif";
	auxImg.src = ICONPATH + "treeLineLastClose.gif";
	auxImg.src = ICONPATH + "treeLineNodeClose.gif";
	auxImg.src = ICONPATH + "treeBlank.gif";
	auxImg.src = ICONPATH + "treeLineLast.gif";
	auxImg.src = ICONPATH + "treeLineNode.gif";
	auxImg.src = ICONPATH + "treeFolderClose.gif";
	auxImg.src = ICONPATH + "treeFolderOpen.gif";
	auxImg.src = ICONPATH + "treeFolderRoot.gif";
	auxImg.src = ICONPATH + "treeDocFile.gif";
	auxImg.src = ICONPATH + "buttonQuestion.gif";
}

function treeView() {
	this.html = null;
	this.topNode = null;
	this.currentNode = null;
	this.drawTree = drawTree;
	this.drawNode = drawNode;
	//this.expandNode = expandNode;
	//this.openNode = openNode;
	this.div = null;
	this.target = null;
	this.dynamicTree = null;
	this.dynamicFile = null;
}

function node(name, type, state, href, id, tooltip) {
	this.name = name;
	this.type = type;
	this.state = (state == null) ? stateClose : state;
	this.href = (href == null) ? "" : href;
//	this.id = (id == null) ? 0 : id;
	this.id = id;
	this.ref = "";
	this.left = "";
	this.mom = null;
	this.kids = null;
	this.folders = null;
	this.files = null;
	this.appendNode = appendNode;
	this.isRelated = isRelated;
	this.nodeId = nodeId++;
	
	this.tooltip = tooltip;
	//this.tooltip = (tooltip == null) ? name : tooltip;
	//this.showTooltip = (tooltip != null);
	//this.tree = tree;
}

function isRelated(node) {
	var ref = node;
	while (ref != null) {
		if (this.id == ref.id) return -1;
		ref = ref.mom;
	}
	return 0;
}

function appendNode(thekid) {
	thekid.mom = this;
	if (this.kids == null) this.kids = new Array();
	this.kids[this.kids.length] = thekid;
	if (thekid.type & typeFolder){
		if (this.folders == null) this.folders = new Array();
		this.folders[this.folders.length] = thekid;
	} else {
		if (this.files == null) this.files = new Array();
		this.files[this.files.length] = thekid;
	}
	return thekid;
}

function expandNode(tree, node, time) {
	activeTree = tree;
	currentNode = node.nodeId;
	var tl= true;
	if ( treeElement != null && tree == treeElement)
	{ 
		if (time !=""||(time == "" && (node.id == "PROGRAM"||node.id == "FORM"||node.id == "USPIDB"||node.id == "MultiYear")))
		tl = false;
	}
	node.state ^= stateExpand;
	if ((!(node.state & stateExpand) || node.files != null || node.folders != null) && tree.div != "treeDefinition" && tl) {
		if ((this.currentNode != null) && (this.currentNode != node)) {
			if ((this.currentNode.state & stateOpen) && node.isRelated(this.currentNode)) {
				this.openNode(node);
				return;
			}
		}
		tree.drawTree();
	} else {
		this.currentNode = node;
		node.files = null;
		node.folders = null;
		
		var parent = (node.mom.id != null?node.mom.id:"");
		
		if (node.id.indexOf(":B") != -1)
			parent = (node.mom.mom.id != null?node.mom.mom.id:parent);
		
		var extraParameter = document.location.search;
		if (extraParameter !=null) extraParameter = "&" + extraParameter.substring(1);
		//document.getElementById("iFrameTree").src = "../ndb/reporttree.aspx?tree=" + tree.div + "&id=" + node.id + "&time=" + time + extraParameter;
		document.getElementById("iFrameTree").src = "../ndb/reporttree.aspx?tree=" + tree.div + "&id=" + node.id + "&time=" + time + "&parent=" + parent + extraParameter;
	}
}

function getNewNode(name, type, state, href, id, tooltip) {
	return new node(name, type, state, href, id, tooltip);
}

function openNode(node, bNoDraw) {
	if (node != this.currentNode) {
		node.state = node.state ^= stateOpen;
		if (this.currentNode != null) this.currentNode.state &= ~stateOpen;
		if ((node.mom != null) && !(node.mom.state & stateExpand)) node.mom.state += stateExpand;
		this.currentNode = node;
	}
	if (bNoDraw != true) {
		this.drawTree();
	}
}

function getImage(type, state, haveKids) {
	if (type & typeRoot) {
		return folderRoot;
	}
	if (type & typeFolder) {
		if ((state & (stateOpen | stateExpand)) && haveKids) return folderOpen;
		else return folderClose;
		//automatic calculated the lastNode
		//else { if (haveKids) { return folderClose; } else { return docFile; } };
	}
	if (type & typeFile) {
		return docFile;
	}
}

function drawTree() {
	document.getElementById(this.div).innerHTML = this.drawNode(this.topNode);
}

function drawNode(node) {
	var html, tag, kid;
	//var hasChildren = (node.folders == null || node.folders.length == 0) && (node.files == null || node.files.length == 0) ? 0 : 1;
	
	html = "<table border=0 cellspacing=0 cellpadding=0 class=treetable>";
	html += "<tr valign=middle>";
	html += "<td nowrap>" + node.left + "</td>";
	
	//html += "<td><a href=" + node.href + ">";
	//html += getImage(node.type, node.state, (node.folders != null || node.files != null)) + "</a></td>";
	//html += "<td nowrap class=margin><A name='node" + node.nodeId + "' id='" + node.id + "' class=folderitemhref href=javascript:openFolder('" + node.name.replace(/ /g,'%20') + "','" + node.href + "')>" + node.name + "</a></td>";

	if (node.href != "") {
		//tag = "<A name='node" + node.nodeId + "' id='" + node.id + "' class=folderitemhref href=javascript:openFolder('" + node.name.replace(/ /g,'%20') + "','" + node.href + "')>";
		tag = "<A name='node" + node.nodeId + "' id='" + node.id + "' class=treeItem href=javascript:openFolder(\"" + node.href + "\",\"" + node.name.replace(/ /g,'%20') + "\",\"" + node.id + "\")>";
		tagA = "</a>";
		tagDescription = "";
		if (node.tooltip != null){
			tagDescription= "&nbsp;&nbsp;<A href='' onclick=\"showDefinition('" + node.id + "');return false;\" onmouseover=\"popup('" + node.tooltip + "')\" onmouseout='kill()'>";
			tagDescription +=  buttonQuestion;+ "</A>"; 
		} 
	} else {
		tag = ""; tagA = "";tagDescription= "";
	}
	html += "<td>" + tag + getImage(node.type, node.state, (node.folders != null || node.files != null)) + tagA + "</td>";
	html += "<td nowrap class=treeItem>" + tag + node.name + tagA + tagDescription +  "</td>";

	//html += "<td>" + getImage(node.type, node.state, (node.folders != null || node.files != null)) + "</td>";
	//html += "<td nowrap class=margin><div class=folderitem>" + node.name + "</div></td>";

	html += "</tr></table>\n";

	if ((node.folders != null || node.files != null) && (node.state & stateExpand)) {
	
		var last = (node.folders == null) ? 0 : node.folders.length;
		for (var i = 0; i < last; i++) {
			kid = node.folders[i];
			kid.ref = node.ref + ".folders[" + i + "]";
			if (node.mom != null) {
				if ((node == node.mom.folders[node.mom.folders.length - 1]) && (node.mom.files == null)) node.left = node.mom.left + lineBlank;
				else node.left = node.mom.left + lineVert;
			}
			if (i == (last - 1)) if (kid.folders == null && kid.files == null) {
			//if (i == (last - 1)) if (kid.folders == null || kid.files == null) {
				if (node.files == null) kid.left = lineLastClose;
				//if (node.folders == null || node.files == null) kid.left = lineLast;
				else kid.left = lineNodeClose;
//				if (node.files == null) kid.left = lineLast;
//				else kid.left = lineNode;
			} else {
				if (kid.state & stateExpand) kid.left = lineLastOpen;
				else kid.left = lineLastClose;
			} else if (kid.folders == null && kid.files == null) kid.left = lineNodeClose;
			//} else if (kid.folders == null && kid.files == null) kid.left = lineNode;
			else {
				if (kid.state & stateExpand) kid.left = lineNodeOpen;
				else kid.left = lineNodeClose;
			}
			tag = "<A href=javascript:expandNode(" + this.div + "," + this.div + ".topNode" + kid.ref + ",\"" + tt + "\")>";
			kid.left = node.left + tag + kid.left + "</A>";
			html += this.drawNode(kid);
		}
		
		var last = (node.files == null) ? 0 : node.files.length;
		for (var i = 0; i < last; i++) {
			kid = node.files[i];
			kid.ref = node.ref + ".files[" + i + "]";
			if (node.mom != null) {
				if ((node == node.mom.folders[node.mom.folders.length - 1]) && node.mom.files == null) node.left = node.mom.left + lineBlank;
				else node.left = node.mom.left + lineVert;
			}
			if (i == (last - 1)) kid.left = lineLast;
			else kid.left = lineNode;

			kid.left = node.left + kid.left;
			
			html += "<table border=0 cellspacing=0 cellpadding=0 class=treeTable>";
			html += "<tr valign=middle>";
			html += "<td nowrap>" + kid.left + "</td>";
			//html += "<td><A class=fileitem href=javascript:openFile('" + kid.name.replace(/ /g,'%20') + "','" + kid.href + "')>" + getImage(kid.type) + "</A></td>";
			//html += "<td nowrap><A name='node" + kid.nodeId + "' id='" + kid.id + "' class=fileitem href=javascript:openFile('" + kid.name.replace(/ /g,'%20') + "','" + kid.href + "')>" + kid.name + "</A></td>";
//			html += "<td><A class=treeItem href=javascript:openFile('" + kid.href + "','" + kid.name.replace(/ /g,'%20') + "','" + kid.id + "')>" + getImage(kid.type) + "</A></td>";
//			html += "<td nowrap><A name='node" + kid.nodeId + "' id='" + kid.id + "' class=treeItem href=javascript:openFile(\"" + kid.href + "\",\"" + kid.name.replace(/ /g,'%20') + "\",\"" + kid.id + "\")>" + kid.name + "</A>";
			if (document.title.indexOf("Update Element Description") > -1)
			{
				html += "<td><A class=treeItem href=javascript:openFile('" + kid.href + "','" + kid.name.replace(/ /g,'%20') + "','" + kid.id + "','" + node.id +"')>" + getImage(kid.type) + "</A></td>";
				html += "<td nowrap><A name='node" + kid.nodeId + "' id='" + kid.id + "' class=treeItem href=javascript:openFile(\"" + kid.href + "\",\"" + kid.name.replace(/ /g,'%20') + "\",\"" + kid.id + "\",\"" + node.id + "\")>" + kid.name + "</A>";
			}
			else
			{
				html += "<td><A class=treeItem href=javascript:openFile('" + kid.href + "','" + kid.name.replace(/ /g,'%20') + "','" + kid.id + "','" + "" +"')>" + getImage(kid.type) + "</A></td>";
				html += "<td nowrap><A name='node" + kid.nodeId + "' id='" + kid.id + "' class=treeItem href=javascript:openFile(\"" + kid.href + "\",\"" + kid.name.replace(/ /g,'%20') + "\",\"" + kid.id + "\",\"" + "" + "\")>" + kid.name + "</A>";
			}
			if (kid.tooltip != null){
				//html += "&nbsp;&nbsp;<A href='' onclick=\"showDefinition('" + kid.id + "');return false;\" onmouseover=\"popup('" + kid.tooltip + "')\" onmouseout='kill()'>";
				if ((document.title.indexOf("Update Element Description") > -1) ||
					(document.title.indexOf("Update Data Definition") > -1))	//CER 1439
				//if (document.title.indexOf("Update Element Description") > -1)
					html += "&nbsp;&nbsp;<A href='' onclick=\"showDefinition('" + kid.id + "');return false;\">";	
				else
					html += "&nbsp;&nbsp;<A href='' onclick=\"showDefinition('" + kid.id + "');return false;\" onmouseover=\"popup('" + kid.tooltip + "')\" onmouseout='kill()'>";

				if (document.title.indexOf("Update Element Description") > -1)
					html += "</A>"; 
				else
				{	
					// for the purpose of showing definition's different status
					if (kid.tooltip ==1)
						html +=  toBeReviewed;
						else if ( kid.tooltip ==2)
								html += toBeConfirmed;
							else if ( kid.tooltip ==3)
									html +=  complete;
								else 
									html +=  buttonQuestion;
				    
					html += "</A>";  
				}
			}
			html += "</td>";
			html += "</tr></table>\n";

		}
	}

	return html;
}

/*
//Event

function expandNode(node) {

	currentNode = node.nodeId;
	node.state ^= stateExpand;
	//if (!(node.state & stateExpand)) {
		if ((this.currentNode != null) && (this.currentNode != node)) {
			if ((this.currentNode.state & stateOpen) && node.isRelated(this.currentNode)) {
				this.openNode(node);
				return;
			}
		}
		//this.drawTree();
		tree1.drawTree();
*/
/*
	} else {
		this.currentNode = node;
		node.files = null;
		node.folders = null;
		//top.main.treestore.document.location = "treemenuUpdate.jsp?id=" + node.id;
	}	
*/
//}

/*
function openFolder(menuid, fileName) {
	var doc = this.document;
	for (var i=0; i<doc.anchors.length; i++) {
		if (doc.anchors(i).className.toLowerCase() == "fileselected") doc.anchors(i).className = "fileitem";
		if (doc.anchors(i).className.toLowerCase() == "folderselected") doc.anchors(i).className = "folderitem";
	}
	if (doc.anchors(menuid) != null)
		doc.anchors(menuid).className = "folderselected";
	//this.currentFile = fileName;
	//frames['sidemain'].location.replace(fileName);
	alert(fileName);
}

function openFile(menuid, fileName) {
	var doc = this.document;
	for (var i=0; i<doc.anchors.length; i++) {
		if (doc.anchors(i).className.toLowerCase() == "fileselected") doc.anchors(i).className = "fileitem";
		if (doc.anchors(i).className.toLowerCase() == "folderselected") doc.anchors(i).className = "folderitem";
	}
	if (doc.anchors(menuid) != null)
		doc.anchors(menuid).className = "fileselected";
	//this.currentFile = fileName;
	//frames['sidemain'].location.replace(fileName);
	alert(fileName);
}
*/

function openFolder(href, name, id) {
	if (treeElement != null && href == 'timeGroup'&&!td){
		
		tt = id;
		td = true;
		
		if (treeElement.topNode.folders[2]!= null)
		{
			expandNode(treeElement, treeElement.topNode.folders[0], tt);
			expandNode(treeElement, treeElement.topNode.folders[1], tt);
			expandNode(treeElement, treeElement.topNode.folders[2], tt);
		}
		else if (treeElement.topNode.folders[1]!= null)
		{
			expandNode(treeElement, treeElement.topNode.folders[0], tt);
			expandNode(treeElement, treeElement.topNode.folders[1], tt);
		}
		
		else 
			expandNode(treeElement, treeElement.topNode.folders[0], tt);
		
		}
	eval(href + ".addCriteria(new criteria(\"" + id + "\",\"" + name + "\"));");
    eval(href + ".draw();");

}

//function openFile(href, name, id) {
function openFile(href, name, id, pid) {
    //* YL
    var cannedReportId = document.getElementById("cannedReportId");
    //CR 1727
    var ReportIdMG = document.getElementById("ReportIdMG");
    if (treeElement != null&& href == 'timeGroup'&&!td){
		tt = id;
		td = true;
		
		if (treeElement.topNode.folders[2]!= null)
		{
			expandNode(treeElement, treeElement.topNode.folders[0], tt);
			expandNode(treeElement, treeElement.topNode.folders[1], tt);
			expandNode(treeElement, treeElement.topNode.folders[2], tt);
		}
		else if (treeElement.topNode.folders[1]!= null)
		{
			expandNode(treeElement, treeElement.topNode.folders[0], tt);
			expandNode(treeElement, treeElement.topNode.folders[1], tt);
		}
		else
			expandNode(treeElement, treeElement.topNode.folders[0], tt);
		
		}

    var timeCriteriaExists = false;
    if (cannedReportId != null){
		if (timeGroup.criterias == null || timeGroup.criterias.length == 0) timeCriteriaExists = false;
		else if (href == 'timeGroup' && timeGroup.criterias[0].id == id) timeCriteriaExists = false;
		else timeCriteriaExists = true;
    }

    //CR 1727
 
    if ( ReportIdMG != null) {
        if (timeGroup.criterias == null || timeGroup.criterias.length == 0) tr = false;
        else if (href == 'timeGroup' && timeGroup.criterias[0].id == id) tr = false;
        else tr = true;
    }

    if (ReportIdMG != null) {
        if (elementGroup.criterias == null || elementGroup.criterias.length == 0) ee = false;
        else if (href == 'elementGroup' && elementGroup.criterias[0].id == id) ee = false;
        else ee = true;
    }

    var projectCriteriaExists = false;
    if (cannedReportId != null){
		if (projectGroup.criterias == null || projectGroup.criterias.length == 0) projectCriteriaExists = false;
		else if (href == 'projectGroup' && projectGroup.criterias[0].id == id) projectCriteriaExists = false;
		else projectCriteriaExists = true;
    }

        
	eval(href + ".addCriteria(new criteria(\"" + id + "\",\"" + name + "\"));");
	//eval(href + ".draw();");
	eval(href + ".draw(" + pid + ");");

 	
	//* YL
	var selectFiscalYear = document.getElementById("selectFiscalYear");
	var selectQuarter = document.getElementById("selectQuarter");
    if (cannedReportId == null)
        //if (ReportIdMG == null)
        //    return;
        //else if (ee && !timeCriteriaExists)
        //    return;
        //else    {
        //    switch (ReportIdMG.value) {
        //        //case 'MG2': fillReportYearDropdownList(selectFiscalYear, 2018, 7); break;
        //        case 'MG2': break;

        //        default: break;

        //    }
        //}
        return;
        else
            if (href == 'timeGroup' && !timeCriteriaExists) {
                switch (cannedReportId.value) {
                    case 'SNFA021R1': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'RAWICSAM': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'RAWICMISC': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'RAWICEBT': fillReportYearDropdownList(selectFiscalYear, id, 7); break;

                    case 'SNFA138R1': fillReportYearDropdownList(selectFiscalYear, id, 3); break;
                    case 'SNFA019R1': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'SNFA120R1':
                        if (timeGroup.criterias[0].name.valueOf() < 2010)
                            fillReportYearDropdownList(selectFiscalYear, id, 2);
                        else
                            fillReportYearDropdownList(selectFiscalYear, id, 5);
                        break;
                    case 'SNFA038LR2': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'CN-ARTMII': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CN-NSLPE': fillReportYearDropdownList(selectFiscalYear, id, 3); break;
                    case 'CN-DCV': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CN-DCI': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CN-SFSP': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CNFSMIPSUS': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'WICTECHSAM': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'CN-TN': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'WICTECHSAM': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    //FPRS release 5.12
                    case 'CN-ARTMI': fillReportYearDropdownList(selectFiscalYear, id, 3); break;
                    case 'CN-FSMI-GE': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CN-FSMI-FS': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'TEFAPINFGE': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'SNAP-HIP': fillReportYearDropdownList(selectFiscalYear, id, 4); break;
                    case 'CN-FSMI': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'TEFAPINFRU': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //FPRS Release 5.13		
                    case 'CNCACFPCCW': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CN-CGP': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CN-HFC': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'FS-ED-OR': fillReportYearDropdownList(selectFiscalYear, id, 5); break; //CR 2076
                    // change from 2 year to 5 year CR2131
                    case 'FS-CE': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'SNAP-IP': fillReportYearDropdownList(selectFiscalYear, id, 4); break;
                    //FPRS Release 5.15
                    case 'WICTECSTND': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'WICTECHMIS': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'CNSFSPWIC': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CNSFSPHDFB': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case 'CNSFSPSNAP': fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //FPRS Release 6.1
                    case 'SNAP-ED': fillReportYearDropdownList(selectFiscalYear, id, 2); break;

                    //FPRS Release 5.20
                    case 'SNAP-AAFFI': fillReportYearDropdownList(selectFiscalYear, id, 3); break;

                    //FPRS Release 5.21 
                    case 'WICBFBO2Y': fillReportYearDropdownList(selectFiscalYear, id, 2); break;

                    //FPRS Release 5.22  
                    case 'WICPNRP': fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case 'CNTNNCG': fillReportYearDropdownList(selectFiscalYear, id, 4); break;

                    //FPRS Release 5.23 
                    case 'CNSFSPWICF': fillReportYearDropdownList(selectFiscalYear, id, 2); break;
                    //CR 2501 
                    case 'CNSFSPWICF5': fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //FPRS Release 5.25
                    case "SNAP-NAC": fillReportYearDropdownList(selectFiscalYear, id, 3); break;
                    case "WIC-NEI": fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //FPRS Release 5.26
                    case "CNHHFKAADM": fillReportYearDropdownList(selectFiscalYear, id, 2); break;
                    case "CNF2SIMPL": fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //FPRS Release 5.28 
                    case "SNAP-FARM": fillReportYearDropdownList(selectFiscalYear, id, 2); break;
                    case "CNF2SPLAN": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //FPRS Release 5.29 
                    case "FDPNE-2YR": fillReportYearDropdownList(selectFiscalYear, id, 2); break;
                    //FPRS Release 5.31
                    case "SNAP-PTI": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case "SBP": fillReportYearDropdownList(selectFiscalYear, id, 3); break;

                    //FPRS Release 6.2
                    case "CNF2SSUPP": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case "CNF2STEAM": fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //FPRS PDCR
                    case "WICINF.MIS": fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    case "WICINF.EBT": fillReportYearDropdownList(selectFiscalYear, id, 7); break;

                    //FPRS PDCR 6.5.0.1		

                    case "CN-NSLPE2": fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //FPRS PDCR 6.6.0.1		 
                    case "CNCACFPAUD": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case "CN-TERR": fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //FPRS Release 6.7 (part 1, including CR2048, CR2054, CR2075,		   

                    case "CNHHFKADEM": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case "CNF2SEVENT": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case "WICSPGMINI": fillReportYearDropdownList(selectFiscalYear, id, 5); break;


                    //      FPRS PDCR Release 6.7.0.1 
                    case "CNFSMICMTS": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case "WIC-BFLSC": fillReportYearDropdownList(selectFiscalYear, id, 7); break;
                    // FPRS PDCR Release 6.8.0.3  
                    case "SNAPHBHSPI": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //Release 20150227 
                    case "CNOPSRCPNC": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    case "CNOPSLWPSS": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //Release 20150317 
                    case "CNPROSTNRD": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //Release CR2161
                    case "CNFSMIPROS": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //Release 20151230  
                    case "CNF2STRAIN": fillReportYearDropdownList(selectFiscalYear, id, 5); break;
                    //Release 20180828 CR 2354
                    case "CNCACFPMTR": fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //CR 2548&2675
                    case 'CNF2SRELL': fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    //CR 2575
                    case 'PCNANSLPE': fillReportYearDropdownList(selectFiscalYear, id, 3); break;

                    //CR 2587
                    case "CNOPSEA": fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                    case "SNFA020R1":
                    //CR 2223, 2224, 2225
                    case 'CN-ICN':
                    case 'CN-ICN-FS':
                    case 'CN-ICN-GE':
                    //CR 2236, 2237, 2238
                    case 'WICTECHADM':
                    case 'WICEBTPLAN':
                    case 'WICEBTIMPL':
                    //CR2249,2250,2251
                    case 'CNTECHINVT':
                    case "WICMISIMPL":
                    case "WICMISPLAN":
                    //CR2259
                    case "CNF2SPLANQ":
                    //CR2310
                    case "CNCACFPTRA":
                    //CR2346
                    case "CNSFSPSNFF":
                    //CR2357
                    case "CNICNSTAR":
                    case "CNF2STRNCU":
                    //CR2406 2395,2394,2393
                    case "CN-ALLIED":
                    case "CNSFSPRDEM":
                    case "CNTNINNOV":
                    case "CNTNESTAR":
                    case "FD-TRADEMI":
                    //CR 2452
                    case "CN-ICN-CICN":
                    //CR 2454
                    case "CN-F2S-REGGT":
                    //CR 2447
                    case "CN-F2S-SA":
                    //CR 2460 ReportId need Capital
                    case "CN-NSLPE-V5":
                    //CR 2457
                    case "CN-SFSP-DEMO":
                    //CR 2478
                    case "CN-F2S-GATHR":
                    //CR 2504
                    case "PCFCRSAEO":
                    case "PCNCRSAEO":
                    case "PCNCRRSAA":
                    //CR 2505
                    case "CNF2STRNKY5":
                   //CR 2525
                    case "PCNFFASSO":
                    //CR 2527
                    case "CNSBP":
                    //CR 2533
                    case "CNCCC":
                    //CR 2563
                    case "CNF2SNINST":
                    //CR 2562
                    case "WICINF2YR": 
                    //CR 2581
                    case "PCNCHRA":
                    //CR 2582
                    case "PCNCHTG":
                    //CR 2590
                    case "CNSBPEXP":   
                    //CR 2614
                    case "CNPROCUTRA":
                    //CR 2620
                    case "CNF2SCT":
                    //CR 2608
                    case "CNTIFCAG":
                    //CR 2632
                    case "CNHMISUMMI":
                    //CR 2639
                    case "CNOPSS23":

                        fillReportYearDropdownList(selectFiscalYear, id, 5); break;

                        if (timeGroup.criterias[0].name.valueOf() < 2010)
                            fillReportYearDropdownList(selectFiscalYear, id, 2);
                        else
                            fillReportYearDropdownList(selectFiscalYear, id, 5);
                        break;

                    default: break;
                }
                //}

                if (cannedReportId.value == 'SNFA038LR1' || cannedReportId.value == 'RAWICEBT') {
                    if ((href == 'timeGroup' && !timeCriteriaExists && projectCriteriaExists) ||
                        (href == 'projectGroup' && !projectCriteriaExists && timeCriteriaExists)
                    ) {
                        if (projectGroup.criterias[0].id == 'WICINF') {
                            fillReportYearDropdownList(selectFiscalYear, timeGroup.criterias[0].id, 2);
                            document.getElementById("divQuarter").style.visibility = "hidden";
                            document.getElementById("selectQuarter").style.visibility = "hidden";
                        } else {
                            fillReportYearDropdownList(selectFiscalYear, timeGroup.criterias[0].id, 7);
                            document.getElementById("divQuarter").style.visibility = "visible";
                            document.getElementById("selectQuarter").style.visibility = "visible";
                        }
                    }
                }
            }
}




//Criterias Selection
/*
var criteriaTime = 1;
var criteriaLocation = 2;
var criteriaElement = 3;
var criteriaProgram = 4;
*/

//function drawTable() {
function drawTable(pid) {
	//this.addCriteria(new criteria(cv));
	var aCriteria = (this.autoSort) ? this.criterias.sort(criteriaSort) : this.criterias;
	var html = "<table id=" + this.id + " border=0 cellspacing=0 cellpadding=0 width=100% bgcolor=#eeeee>";
	for (var i = 0; i < aCriteria.length; i++) {
		html += "<tr><td valign=center><ul class=clsReportCriteriaBullet><li type=disc><font style='color: #003399'>" + aCriteria[i].name + "</font></li></ui></td>";
		html += "<td valign=center width=15%>";

		if (i == 0 || this.autoSort)
			html += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
		else
			html += "<a href=\"javascript:" + this.varName + ".moveUp('" + aCriteria[i].id + "');\" title='Move this crieria up'><img src='../images/buttonUp.gif' border=0 width=11></a>&nbsp;&nbsp;";

		if (i == (aCriteria.length - 1) || this.autoSort)
			html += "<img src='../images/1pix.gif' border=0 width=11>&nbsp;&nbsp;";
		else
			html += "<a href=\"javascript:" + this.varName + ".moveDown('" + aCriteria[i].id + "');\" title='Move this crieria down'><img src='../images/buttonDown.gif' border=0 width=11></a>&nbsp;&nbsp";

		html += "<a href=\"javascript:" + this.varName + ".removeCriteria('" + aCriteria[i].id + "');\" title='Delete this criteria'><img src='../images/buttonDelete.gif' border=0 width=11></a></td></tr>";
        // for the purpose of updating element definition and note
        //document.getElementById("iFrameDefinition").src = "showDefinition.aspx?id=" + aCriteria[i].id;	//CER 1439 comment out and modified
        if 	(document.getElementById("iFrameDefinition"))	
        {		
			if (document.title.indexOf("Definition") > -1)
				document.getElementById("iFrameDefinition").src = "showDefinition.aspx?id=" + aCriteria[i].id;
			else	//Editting Element Description
				//document.getElementById("iFrameDefinition").src = "showElementDescription.aspx?id=" + aCriteria[i].id + "&pid=" + parent.currentNode.id;	
				//document.getElementById("iFrameDefinition").src = "showElementDescription.aspx?id=" + aCriteria[i].id + "&pid=" + currentNode.id + "&ename=" + aCriteria[0].name;	
				document.getElementById("iFrameDefinition").src = "showElementDescription.aspx?id=" + aCriteria[i].id + "&pid=" + pid;	
		}
	}
	html += "</table>";
    document.getElementById(this.id).innerHTML = html;

    refreshProgramYearList();
}

function criteriaGroup(id, varName, minNumber, maxNumber, autoSort) {
	this.id = id;
	this.varName = varName;
	this.addCriteria = addCriteria;
	this.removeCriteria = removeCriteria;
	this.moveUp = moveUp;
	this.moveDown = moveDown;
	this.criterias = null;
	this.draw = drawTable;
	this.autoSort = (autoSort == null) ? false : autoSort;
	this.minNumber = (minNumber == null) ? 0 : minNumber;
	this.maxNumber = (maxNumber == null) ? 9999 : maxNumber;
}

function criteria(id, name) {
	this.id = id;
	this.name = name;
}

function addCriteria(thisCriteria) {
	if (this.criterias == null) this.criterias = new Array();
	//TODO: check for duplicate

	if (this.criterias.length >= this.maxNumber) {
		alert("Maximum number of criteria reached. Can't add more criteria");
		return;
	}

    var isDuplicate = false;

   
    
   

	for (var i = 0; i < this.criterias.length; i++) {
        if (this.criterias[i].id == thisCriteria.id) {
            isDuplicate = true; return;
        }
        //CR 1727
        else {
            var ReportIdMG = document.getElementById("ReportIdMG");
            if (ReportIdMG != null) {
                if (ReportIdMG.value.substring(0, 5) == "NDBMG") {
                    //In SaveSpecs, elementIds are saved with colons, ex: 3001::, remove extra colons.
                    if (Math.floor(this.criterias[i].id.replace('::','') / 1000) != Math.floor(thisCriteria.id.replace('::','') / 1000)) {
                        alert("Please select elements from the same program");
                        return;
                    }
                }
            }
		}
    }


	if (isDuplicate == false) {
		this.criterias[this.criterias.length] = thisCriteria;
		//if (this.criterias.length == this.maxNumber)
	}
	document.getElementById(this.id.replace('table', 'img')).src = "../images/" + ((this.criterias.length >= this.minNumber) ? "buttonCheck.gif" : "buttonUnCheck.gif");

    
}

function criteriaSort(a, b) {
	return (a.id < b.id) ? -1 : 1;
}

function removeCriteria(id) {
	var ind;
	if (treeElement != null && id == tt)
	{
		tt = "";
		td = false;
		if (treeElement.topNode.folders[2]!= null)
		{
			expandNode(treeElement, treeElement.topNode.folders[0], "");
			expandNode(treeElement, treeElement.topNode.folders[1], "");
			expandNode(treeElement, treeElement.topNode.folders[2], "");
		}
		else if (treeElement.topNode.folders[1]!= null)
		{
			expandNode(treeElement, treeElement.topNode.folders[0], "");
			expandNode(treeElement, treeElement.topNode.folders[1], "");			
		}
		else
			expandNode(treeElement, treeElement.topNode.folders[0], "");
	}
	for (var i = 0; i < this.criterias.length; i++) {
		if (this.criterias[i].id == id) ind = i;
	}
	for (var i = ind; i < this.criterias.length; i++) {
		this.criterias[i] = this.criterias[i+1];
	}
	this.criterias.length--;
	this.draw();
	document.getElementById(this.id.replace('table', 'img')).src = "../images/" + ((this.criterias.length >= this.minNumber) ? "buttonCheck.gif" : "buttonUnCheck.gif");
       
        // for the purpose of updating element definition and note
    if 	(document.getElementById("iFrameDefinition")){
			treeDeifinition_RemoveCriteria();
		}

	//The blnSNCT013Proceed variable indicates whether or not the user has confirmed to proceed with
	//a SNCT013R1/SNCT014R1 report.  If the user changes report criteria (esp. while a SNCT013R1 or
	//SNCT014R1 is being generated), then blnSNCT013Proceed should be reset to NOT "true".  
	//Doing so insure that the confirm message box will re-appear if the user requests another
	//SNCT013R1 or SNCT014R1 report on the same GetOutputReport.aspx page.
	if(document.getElementById("blnSNCT013Proceed"))
		document.getElementById("blnSNCT013Proceed").value = "false";
	
    if (this.id == 'tableTime') removeReportYearSelection();

    
}



function moveUp(id) {
	for (var i = 0; i < this.criterias.length; i++) {
		if (this.criterias[i].id == id && (i > 0)) {
			var tmp = this.criterias[i-1];
			this.criterias[i-1] = this.criterias[i];
			this.criterias[i] = tmp;
			break;
		}
	}
	this.draw();
}

function moveDown(id) {
	for (var i = 0; i < this.criterias.length; i++) {
		if (this.criterias[i].id == id && (i  < (this.criterias.length - 1))) {
			var tmp = this.criterias[i];
			this.criterias[i] = this.criterias[i+1];
			this.criterias[++i] = tmp;
			break;
		}
	}
	this.draw();
}




// CER 1369, adding report year selection criteria   Ying 04/24/2007
function fillReportYearDropdownList(ddl,grantYr, grantLength){

	ddl.length = 0;
	ddl[0] = new Option("", "", false);
	var reportYr= grantYr.substring(0,4);
	for (i=1; i<=grantLength; i++) {
	    ddl[i] = new Option(reportYr, reportYr, false);
	    reportYr++;
	}
}


function removeReportYearSelection(){

	var selectFiscalYear = document.getElementById("selectFiscalYear");
	var selectQuarter = document.getElementById("selectQuarter");
	if (selectFiscalYear != null) { selectFiscalYear.length =0; selectFiscalYear.selectedIndex=-1;}
	if (selectQuarter != null) { selectQuarter.selectedIndex=-1;}
}


	
	//* YL commented by Kavitha since blocking the fiscal year list
	/*var cannedReportId = document.getElementById("cannedReportId");
	var selectFiscalYear = document.getElementById("selectFiscalYear");
	var selectQuarter = document.getElementById("selectQuarter");
	if (cannedReportId.value == 'SNFA021R1') {
	   if (1989 <= id && id <= 2999) {
	      selectFiscalYear.length = 0;
	      selectQuarter.selectedIndex = -1;
	   }   
	}
	else if (cannedReportId.value == 'SNFA138R1') {
	   if (1989 <= id && id <= 2999) {
	      selectFiscalYear.length = 0;
	   }
	}*/

//for MG2 report, whenever criteria being added or removed, refresh the program year list on the fly.
function refreshProgramYearList() {

    //refresh only if the field exists:
    if (!$('#timeList').length) { return; }

    var t = ""; l = ""; e = "";
    if (timeGroup.criterias != null) {
        for (var i = 0; i < timeGroup.criterias.length; i++) {
            t += timeGroup.criterias[i].id + ",";
        }
    }

    if (locationGroup.criterias != null) {
        for (var i = 0; i < locationGroup.criterias.length; i++) {
            l += locationGroup.criterias[i].id + ",";
        }
    }

    if (elementGroup.criterias != null) {
        for (var i = 0; i < elementGroup.criterias.length; i++) {

            //if element Id ends with ::, then remove the trailing ::
            if (elementGroup.criterias[i].id.match(/\:\:$/))
                elementGroup.criterias[i].id = elementGroup.criterias[i].id.replace('::', '');

            e += elementGroup.criterias[i].id + ",";
        }
    }

    var txtTime = t.trim(',');
    var txtElement = e.trim(',');

    //either criteria is empty -- empty the list
    if (txtTime == "" || txtElement == "") {
        $('#timeList').html('');
        //console.log("Clear the program year list");
        return;
    }

    //the other way -- use webmethod. uncommented follwoing code will allow using webmethod.
    //var dataVal = JSON.stringify({
    //    'timeId': txtTime,
    //    'elementId': txtElement
    //});

    $.ajax({
        method: "POST",
        url: "AjaxRequest.aspx",
        data: { timeId: txtTime, elementId: txtElement, action: "GetMGProgramYearList" },
        //url: "AjaxRequest.aspx/GetMGProgramYearList",
        //data: dataVal,
        //contentType: "application/json; charset=utf-8",
        dataType: "json"

    }).done(function (data) {

        //var timeList = JSON.parse(data.d)
        var timeList = data;
        $('#timeList').html('');
        for (i = 0; i < timeList.length; i++) {
            var o = new Option(timeList[i].value);

            o.style.fontWeight = timeList[i].attr1 == "1" ? "bold" : "normal";
            $('#timeList').get(0).options.add(o);
        }
        if (!$.trim(data)) {
            console.log("No Program Years");
            $('#timeList').get(0).options.add(new Option("No Reporting Periods available", ""));
        }

    }).fail(function(){

        console.log("Ajax request failed.");
        $('#timeList').get(0).options.add(new Option("Please try again....", ""));
    });
}
