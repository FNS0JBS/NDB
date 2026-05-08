	var defaultToolTipTitle	=	"Quick Tip";
	var defaultToolTipText = "Place your mouse over any of the above search criteria to view quick help on them!";
	
	function resetToolTip() {
		if (toolTipTitle) toolTipTitle.innerHTML = defaultToolTipTitle.bold();
		if (toolTipText) toolTipText.innerHTML = defaultToolTipText;
	}
	
	function showToolTip() {
		if (toolTipTitle) toolTipTitle.innerHTML = this.tipTitle.toString().bold();
		if (toolTipText) toolTipText.innerHTML = this.tipText;
	}
	
	function hideToolTip() {
		resetToolTip();
	}
	
	function ToolTip() {
	}

	function addToolTip(sourceElement, tipTitle, tipText) {
		sourceElement.tipTitle = tipTitle;
		sourceElement.tipText =	tipText;
		sourceElement.onmouseover	=	showToolTip;
		sourceElement.onmouseout = resetToolTip;
	}
	
	function setTitleInfo(tipTitle, tipText) {
		if (toolTipTitle) toolTipTitle.innerHTML = tipTitle.toString().bold();
		if (toolTipText) toolTipText.innerHTML = tipText;
	}
	
	function setTitleInfo(tipTitle, tipText) {
		if (toolTipTitle) toolTipTitle.innerHTML = tipTitle.toString().bold();
		if (toolTipText) toolTipText.innerHTML = tipText;
	}
	
