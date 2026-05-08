<?xml version="1.0"?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" 
      xmlns:msxsl="urn:schemas-microsoft-com:xslt" 
      xmlns:xa="urn:schemas-microsoft-com:xml-analysis:mddataset" 
      xmlns:ndb="ndb" 
      xmlns:ms="urn:schemas-microsoft-com:xslt"
      xmlns:dt="urn:schemas-microsoft-com:datatypes"
      version="1.0">
<xsl:output method='html'/>
<xsl:param name="workbook"/>
<xsl:variable name = "showColNumber">4</xsl:variable> 
<xsl:variable name ="showSubmissionTypeId"><xsl:value-of select="/Submissions/Submission/SubmissionType/@SubmissionTypeId"/></xsl:variable> 
<xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' />

<xsl:template match='/'>

<html xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=UTF-8"/>
<meta name="ProgId" content="Excel.Sheet"/>
<xsl:text disable-output-escaping="yes">
&lt;style>
&lt;!--
@page
	{mso-header-data:&amp;RPage &amp;P of &amp;N;
	margin:.7in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:571.2pt}
tr
	{mso-height-source:userset;
	height:16.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:8pt;
	font-family:Arial, sans-serif;
	border: 0.5pt solid #c0c0c0; 
	padding-left:3pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	mso-number-format:"#,##0_);\(#,##0\)";
	mso-background-source:auto;
	mso-pattern:auto;
	mso-protection:locked visible;
	mso-rotate:0;}
--&gt;
&lt;/style>
</xsl:text>
<xsl:choose>
<xsl:when test="$workbook=1">
<xsl:text disable-output-escaping="yes">
&lt;!--[if gte mso 9]>
&lt;xml&gt;
 &lt;x:WorksheetOptions>
	&lt;x:Print>
   &lt;x:ValidPrinterInfo/>
   &lt;x:Scale>93&lt;/x:Scale>
   &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
   &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
  &lt;/x:Print>
  &lt;x:Selected/>
  &lt;x:DoNotDisplayGridlines/>
 &lt;/x:WorksheetOptions>
&lt;x:PageBreaks>
&lt;x:RowBreaks>
&lt;x:RowBreak>
&lt;x:Row>32&lt;/x:Row>
&lt;/x:RowBreak>
&lt;/x:RowBreaks>
&lt;/x:PageBreaks>
&lt;/xml&gt;
&lt;![endif]--&gt;
</xsl:text>
</xsl:when>
<xsl:otherwise>
<xsl:text disable-output-escaping="yes">
&lt;!--[if gte mso 9]>
&lt;xml&gt;
 &lt;x:ExcelWorkbook>
  &lt;x:ExcelWorksheets>
   &lt;x:ExcelWorksheet>
    &lt;x:Name>Page&lt;/x:Name>
     &lt;x:WorksheetOptions>
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
      &lt;x:Scale>93&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>32&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
    &lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$1:$O$93&lt;/x:Formula>
 &lt;/x:ExcelName>
   &lt;/x:ExcelWorksheet>
  &lt;/x:ExcelWorksheets>
 &lt;/x:ExcelWorkbook>
&lt;/xml&gt;
&lt;![endif]--&gt;
</xsl:text>
</xsl:otherwise>
</xsl:choose>
</head>

<body link="blue" vlink="purple">
<table cellspacing="0">
<col style="mso-width-source:userset;width:29.0pt"/>
<col style="mso-width-source:userset;width:29.0pt"/>
<col style="mso-width-source:userset;width:83.0pt"/>
<col style="mso-width-source:userset;width:52.0pt"/>
<col style="mso-width-source:userset;width:2.0pt"/>
<col style="mso-width-source:userset;width:58.7pt"/>
<col style="mso-width-source:userset;width:24.2pt"/>
<col style="mso-width-source:userset;width:28.7pt"/>
<col style="mso-width-source:userset;width:43.5pt"/>
<col style="mso-width-source:userset;width:20.7pt"/>
<col style="mso-width-source:userset;width:36.7pt"/>
<col style="mso-width-source:userset;width:17.0pt"/>
<col style="mso-width-source:userset;width:18.2pt"/>
<col style="mso-width-source:userset;width:49.9pt"/>
<col style="mso-width-source:userset;width:78.6pt"/>
<!-- page 1 -->
<tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
	<td colspan="15" style='font-size:6pt;border:2.0pt solid #c0c0c0;border-top:none;border-left:none;border-right:none;vertical-align:justify;'> 
		<div align="right">FORM APPROVED OMB NO. 0584-0078</div>
	</td>
</tr>
<tr style='mso-height-source:userset;height:11.32pt;'> 
	<td rowspan = "1" colspan="4" style='vertical-align:bottom;font-weight:bold;font-size:8.0pt;text-align:center;border-left:none;border-bottom:none;'>U.S. DEPARTMENT OF AGRICULTURE</td>
	<td rowspan = "3" colspan="6" style='vertical-align:top;font-size:8.0pt;text-align:left;'>1.&#160;STATE AGENCY
		<br/><br/><span style='font-weight:bold;'>
		&#160;&#160;&#160;&#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
		<br/>
		&#160;&#160;&#160;&#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		</span>
	</td>
	<td rowspan = "5" colspan="5" style='border-left:none;border-right:none;vertical-align:top;text-align:left;'>
	4.&#160;TYPE OF SUBMISSION<br/>&#160;&#160;&#160;&#160;("X" one)<br/><br/>
	<xsl:choose>
		<xsl:when test="$showSubmissionTypeId ='30D'">
			&#160;&#160;&#160;&#160;&#160;A.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;30&#160;-&#160;DAY,&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/><br/><br/>
		</xsl:when>
		<xsl:otherwise>
			&#160;&#160;&#160;&#160;&#160;A.&#160;___&#160;&#160;30&#160;-&#160;DAY <br/><br/>
		</xsl:otherwise>
	</xsl:choose>
	<xsl:choose>
		<xsl:when test="$showSubmissionTypeId ='60D'">
			&#160;&#160;&#160;&#160;&#160;B.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;60&#160;-&#160;DAY&#160;(Optional),&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/><br/><br/>
		</xsl:when>
		<xsl:otherwise>
			&#160;&#160;&#160;&#160;&#160;B.&#160;___&#160;&#160;60&#160;-&#160;DAY&#160;(Optional)<br/><br/>
		</xsl:otherwise>
	</xsl:choose>
	<xsl:choose>
		<xsl:when test="$showSubmissionTypeId ='90D'">
			&#160;&#160;&#160;&#160;&#160;C.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160; X  &#160;</span>&#160;&#160;90&#160;-&#160;DAY,&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/><br/><br/>
		</xsl:when>
		<xsl:otherwise>
			&#160;&#160;&#160;&#160;&#160;C.&#160;___&#160;&#160;90&#160;-&#160;DAY<br/><br/>
		</xsl:otherwise>
	</xsl:choose>
	<xsl:choose>
		<xsl:when test="$showSubmissionTypeId ='CLOSE'">
			&#160;&#160;&#160;&#160;&#160;D.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;CLOSEOUT,&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/>
		</xsl:when>
		<xsl:otherwise>
			&#160;&#160;&#160;&#160;&#160;D.&#160;___&#160;&#160;CLOSEOUT
		</xsl:otherwise>
	</xsl:choose>
	</td>
</tr>
<tr style='mso-height-source:userset;height:30.0pt;'> 
	<td rowspan = "1" colspan="4" style='vertical-align:top;font-size:8.0pt;text-align:center;border-left:none;border-bottom:none;border-top:none'>FOOD AND NUTRITION SERVICE</td>
</tr>
<tr style='mso-height-source:userset;height:30.0pt;'> 
	<td rowspan = "1" colspan="4" style='border-left:none;border-top:none;border-bottom:none;'>&#160;</td>
</tr>    
<tr style='mso-height-source:userset;height:35.0pt;'> 
	<td rowspan = "1" colspan="4" style='vertical-align:top;font-weight:bold;font-size:11.0pt;text-align:bottom;text-align:center;border-left:none;border-bottom:none;border-top:none;'>REPORT OF THE CHILD CARE<br/>FOOD PROGRAM</td>
	<td rowspan = "2" colspan="6" style='vertical-align:top;font-size:8.0pt;text-align:left;'>
	2.&#160;CALENDAR YEAR<br/><br/>
	<span style='font-weight:bold;'>
	&#160;&#160;&#160;&#160;
	<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@CalendarYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@CalendarYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CalendarYear)"/>
	</span>
	</td>
</tr>
<tr style='mso-height-source:userset;height:35.5pt;'> 
	<td rowspan = "1" colspan="4" style='font-weight:bold;font-size:12.0pt;text-align:center;border-left:none;border-bottom:none;border-top:none;'>&#160;</td>
</tr>
<tr style='mso-height-source:userset;height:77.5pt;'> 
	<td rowspan = "1" colspan="4" style='vertical-align:bottom;horizontal-align:middle;font-size:7.0pt;text-align:left;border-left:none;border-top:none;border-bottom:none;'><br/><br/><br/><br/>&#160;State Agency: Submit report according to the instructions<br/>&#160;30, 60, and 90 days following
	the month being reported.
	</td>
	<td rowspan = "1" colspan="6" style='vertical-align:top;font-size:8.0pt;text-align:left;'>
		3.&#160;MONTH<br/><br/>
		<span style='font-weight:bold;'>
		&#160;&#160;&#160;&#160;
		<xsl:value-of select = "substring-before(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@Description, ' ')"/>
<xsl:value-of select = "substring-before(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@Description, ' ')"/>
<xsl:value-of select = "substring-before(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description, ' ')"/>
		</span>
	</td>
	<td rowspan = "1" colspan="5" style='border-left:none;border-right:none;vertical-align:top;text-align:left;'>5.&#160;REIMBURSEMENT METHOD<br/>&#160;&#160;&#160;&#160;(Report in October)<br/><br/>&#160;&#160;&#160;&#160;&#160;A. ___&#160;&#160;Meals Served X Rates<br/><br/>&#160;&#160;&#160;&#160;&#160;B. ___&#160;&#160;Meals Served X Rates<br/>
	&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Compared to Actual Costs</td>
</tr>
<tr style='mso-height-source:userset;height:13.5pt;'> 
	<td rowspan = "1" colspan="15" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART A</td>
</tr>
<tr style='mso-height-source:userset;height:21.0pt;'> 
	<td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>REPORT MONTHLY</td>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>1 - 50 HOMES<br/>(A)</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>51 - 200 HOMES<br/>(B)</td>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>201 - 1000 HOMES<br/>(C)</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>1001+ HOMES<br/>(D)</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;'>TOTAL<br/>(E)</td>
</tr>
<tr style='mso-height-source:userset;height:28.1pt;'> 
	<td rowspan = "2" colspan="1"  style='text-align:center;vertical-align:middle;border-left:none;border-bottom:none;mso-rotate:90;font-family:Arial;font-weight:bold;'>
		<span id="mydiv1" style="width:50.0pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		DAY CARE HOMES
		</span>
	</td>
	<td rowspan = "1" colspan="3" valign="bottom" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>
	6.&#160;No. of sponsoring organizations of day care<br/>&#160;&#160;&#160;&#160;homes administering between .................. 
	</td>
	<xsl:call-template name="FormPartARow">
    <xsl:with-param name="currRowNumber" select="6"/>
    </xsl:call-template>
</tr>
<tr style='mso-height-source:userset;height:28.1pt;'> 
	<td rowspan = "1" colspan="3" valign="bottom" style='vertical-align:bottom;border-left:none;font-size:7.0pt;'>7.&#160;No. of homes for which sponsors are eligible<br/>&#160;&#160;&#160;&#160;to receive reimbursement based on rate<br/>&#160;&#160;&#160;&#160;for...............................................................</td>
    <xsl:call-template name="FormPartARow">
    <xsl:with-param name="currRowNumber" select="7"/>
    </xsl:call-template>
</tr>
  <tr style='mso-height-source:userset;height:13.5pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART B</td>
  </tr>
  <tr style='mso-height-source:userset;height:13.5pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:bottom;text-align:center;border-left:none;border-bottom:none;font-weight:bold;font-size:8.0pt;'>REPORT QUARTERLY</td>
    <td rowspan = "1" colspan="11" style='vertical-align:middle;border-left:none;text-align:center;font-size:9.0pt;border-right:none;font-weight:bold;'>CHILD CARE FOOD PROGRAM</td>
 </tr>
 <tr style='mso-height-source:userset;height:21.0pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:top;text-align:center;border-left:none;border-top:none;border-bottom:none;font-size:8.0pt;font-style:italic;'>(Dec., March, June and Sept.)</td>
	<td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>CHILD CARE CENTERS<br/>(A)</td>
    <td rowspan = "1" colspan="5" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>DAY CARE HOMES<br/>(B)</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;font-size:8.0pt;'>TOTAL<br/>(C)</td>
  </tr>
<tr style='mso-height-source:userset;height:22.9pt;'> 
    <td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;border-bottom:none;font-weight:bold;text-align:center;mso-rotate:90;'>
		<span id="mydiv1" style="width:67.5pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PARTICIPATION
		</span>
   </td>
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>8.&#160;No.&#160;of institutions or sponsors .................. </td>
		<xsl:call-template name="FormPartBRow">
    	<xsl:with-param name="currRowNumber" select="8"/>
    	</xsl:call-template>
</tr>
<tr style='mso-height-source:userset;height:22.9pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:bottom;border-top:none;font-size:7.0pt;'>9.&#160;No. of outlets .............................................</td>
	    <xsl:call-template name="FormPartBRow">
    	<xsl:with-param name="currRowNumber" select="9"/>
    	</xsl:call-template>
</tr>
<tr style='mso-height-source:userset;height:22.9pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:bottom;border-top:none;font-size:7.0pt;'>10.&#160;Average daily attendance of outlets <br/>&#160;&#160;&#160;&#160;&#160;reported on line 9......................................</td>
    	<xsl:call-template name="FormPartBRow">
    	<xsl:with-param name="currRowNumber" select="10"/>
    	</xsl:call-template>
</tr>
  <tr style='mso-height-source:userset;height:13.5pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART C</td>
  </tr>
  <tr style='mso-height-source:userset;height:31.1pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>REPORT IN OCTOBER/MARCH</td>
    <td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>PROPRIETARY<br/>TITLE XX CENTERS<br/>(A)</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>OUTSIDE SCHOOL<br/>HOURS CARE CENTERS<br/>(B)</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>HEAD START<br/>CENTERS<br/>(C)</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;font-size:8.0pt;'>TOTAL<br/>(D)</td>
  </tr>
  <tr style='mso-height-source:userset;height:22.5pt;'> 
    <td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;font-weight:bold;text-align:center;mso-rotate:90;'>
		<span id="mydiv1" style="width:65.5pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PARTICIPATION
		</span>
    </td>
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>11.&#160;No. of institutions.......................................</td>
	    <xsl:call-template name="FormPartCRow">
    	<xsl:with-param name="currRowNumber" select="11"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:22.5pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>12.&#160;No. of outlets.............................................</td>
	    <xsl:call-template name="FormPartCRow">
    	<xsl:with-param name="currRowNumber" select="12"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:22.5pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>13.&#160;Average daily attendance of outlets <br/>&#160;&#160;&#160;&#160;&#160;reported on line 12 ....................................</td>
	    <xsl:call-template name="FormPartCRow">
    	<xsl:with-param name="currRowNumber" select="13"/>
    	</xsl:call-template>
  </tr>
<tr style='mso-height-source:userset;height:13.5pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:bottom;border-left:none;border-bottom:none;text-align:center;font-weight:bold;font-size:8.0pt;'>REPORT MONTHLY</td>
    <td rowspan = "1" colspan="11" style='vertical-align:middle;border-left:none;border-right:none;text-align:center;font-size:9.0pt;font-weight:bold;'>CHILD CARE FOOD PROGRAM COMMODITY DATA</td>
</tr>
<tr style='mso-height-source:userset;height:13.5pt;'> 
	<td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-top:none;text-align:center;font-size:8.0pt;font-style:italic'>(Complete Only for 90-day Report)</td>
	<td rowspan = "1" colspan="5" style='vertical-align:middle;border-top:none;text-align:center;font-size:8.0pt;font-weight:bold;'>CHILD CARE CENTERS</td>
	<td rowspan = "1" colspan="5" style='vertical-align:middle;border-top:none;text-align:center;font-size:8.0pt;font-weight:bold;'>DAY CARE HOMES</td>
<td rowspan = "2" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-size:8.0pt;font-weight:bold;'>E.&#160;TOTAL</td>
</tr>
  <tr style='mso-height-source:userset;height:34.5pt;'> 
	<td rowspan = "2" colspan="4" style='vertical-align:top;border-left:none;border-top:none;text-align:left;font-size:7.0pt;'>
	14.&#160;If State Agency receives only cash lieu of<br/>
	&#160;&#160;&#160;&#160;&#160;&#160;commodities, mark an "X" in Col. A. If not, report in<br/>
	&#160;&#160;&#160;&#160;&#160;&#160;Cols. A&#160;thru E the total number of lunches and<br/>
	&#160;&#160;&#160;&#160;&#160;&#160;suppers served during the month in centers and<br/>
	&#160;&#160;&#160;&#160;&#160;&#160;homes receiving commodity assistance (report<br/>
	&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;'>actual</span> data).
	</td>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>A.&#160;CASH-IN-LIEU ASSISTANCE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>B.&#160;ENTITLEMENT<br/>COMMODITY<br/>ASSISTANCE</td>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>C.&#160;CASH-IN-LIEU ASSISTANCE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>D.&#160;ENTITLEMENT<br/>COMMODITY<br/>ASSISTANCE</td>
</tr>
<tr style='mso-height-source:userset;height:21.8pt;'> 
	<td rowspan = "1" colspan="3" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=14]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=14]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=14]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=14]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=14]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
	</td>
</tr>
<tr style='mso-height-source:userset;height:28.5pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:top;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:left;font-size:7.0pt;'>15.&#160;REMARKS&#160;
		<xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td>
</tr>
<tr style='mso-height-source:userset;height:10.6pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:bottom;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:left;font-size:7.0pt;'>I CERTIFY that this report is true and correct to the best of my knowledge and belief. </td>
</tr>
  <tr style='mso-height-source:userset;height:20.5pt;'> 
    <td rowspan = "2" colspan="7" style='vertical-align:top;border-left:none;font-size:7.0pt;text-align:left;'>16.&#160;SIGNATURE</td>
	<td rowspan = "1" colspan="5" style='vertical-align:top;border-left:none;font-size:7.0pt;text-align:left;'>17.&#160;TITLE</td>
	<td rowspan = "1" colspan="3" style='vertical-align:top;border-right:none;font-size:7.0pt;text-align:left;'>18.&#160;DATE SIGNED
		<br/>&#160;&#160;&#160;&#160;&#160;&#160;<span style='mso-number-format:"mm\/dd\/yy";font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SignDate"/>
		</span>
    </td>    
  </tr>
  <tr style='mso-height-source:userset;height:20.5pt;'> 
    <td rowspan = "1" colspan="8" style='vertical-align:top;border-left:none;border-right:none;text-align:left;font-size:7.0pt;'>19.&#160;ADMINISTERING AGENCY</td>
  </tr>
  <tr style='mso-height-source:userset;height:20.5pt;'> 
    <td rowspan = "1" colspan="7" style='vertical-align:top;border-left:none;border-top:none;border-bottom:2.0pt solid #c0c0c0;text-align:left;font-size:7.0pt;'>STAMP&#160;DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/StampDate"/>
		</span>
    </td>
    <td rowspan = "1" colspan="5" style='vertical-align:top;border-left:none;border-right:none;border-top:none;border-bottom:2.0pt solid #c0c0c0;text-align:left;font-size:7.0pt;'>LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
		</span>
    </td>
    <td rowspan = "1" colspan="3" style='vertical-align:top;border-right:none;border-top:none;border-bottom:2.0pt solid #c0c0c0;text-align:left;font-size:7.0pt;'>LAST UPDATED ON
		<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:23.5pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:top;border-left:none;border-bottom:none;border-right:none;text-align:left;font-size:6.0pt;'>FORM FNS-44&#160;(10-86) Previous editions obsolete<br/>NDB Electronic Version</td>
    <td rowspan = "1" colspan="10" style='vertical-align:top;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:left;font-size:6.0pt;'>
    NO FURTHER MONIES OR OTHER BENEFITS MAY BE PAID OUT UNDER THESE PROGRAMS UNLESS THIS REPORT IS COMPLETE AND FILED
    AS REQUESTED BY EXISTING REGULATIONS&#160;(7 C.F.R. 226)
    </td>
    <td rowspan = "1" colspan="2" style='vertical-align:top;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		<br/>Page 1 of 2
    </td> 
  </tr>

 <tr style='mso-height-source:userset;page-break-before:always;height:8.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
  </tr>
 <tr style='mso-height-source:userset;height:25.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border-top:2.0pt solid #c0c0c0;border-bottom:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>MEALS SERVED - PART D 
    <span style='font-weight:normal;font-style:italic;'>(Complete Monthly)</span>
    </td>
</tr>
<tr style='mso-height-source:userset;height:20.0pt;'> 
	<td rowspan = "2" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;'>MEAL TYPE</td>
	<td rowspan = "1" colspan="11" style='vertical-align:middle;border-left:none;border-right:none;text-align:center;font-size:9.0pt;'>CHILD CARE FOOD PROGRAM</td>
 </tr>
<tr style='mso-height-source:userset;height:20.0pt;'> 
	<td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;font-weight:bold;'>(A)&#160;CHILD CARE CENTERS</td>
	<td rowspan = "1" colspan="5" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;font-weight:bold;'>(B)&#160;DAY CARE HOMES</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;border-right:none;text-align:center;font-size:8.0pt;font-weight:bold;'>(C)&#160;TOTAL</td>
</tr>
<tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;mso-rotate:90;'>
	<span style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
	(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
	BREAKFASTS
	</span>
	</td>  	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
	<span style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
	(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
	FREE
	</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>20</td>
   	<xsl:call-template name="FormPartE1Row">
    <xsl:with-param name="currRowNumber" select="20"/>
    </xsl:call-template>	
</tr>
<tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
   	 <td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>21</td>	
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="21"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>22</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="22"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>23</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="23"/>
    	</xsl:call-template> 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>24</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="24"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>25</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="25"/>
    	</xsl:call-template> 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>26</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="26"/>
    	</xsl:call-template>	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>27</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="27"/>
    	</xsl:call-template> 
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>28</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="28"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;mso-rotate:90;'>
		<span id="mydiv1" style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		LUNCHES
		</span>
	</td> 	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		FREE
		</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>29</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="29"/>
    	</xsl:call-template>     	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>30</td>
 	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="30"/>
    	</xsl:call-template>   
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>31</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="31"/>
    	</xsl:call-template>     	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>32</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="32"/>
    	</xsl:call-template>    	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>33</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="33"/>
    	</xsl:call-template>    
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
   	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>34</td> 	
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="34"/>
    	</xsl:call-template>     	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td> 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>35</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="35"/>
    	</xsl:call-template>    	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>36</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="36"/>
    	</xsl:call-template>   
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>37</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="37"/>
    	</xsl:call-template>    	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;mso-rotate:90;'>
		<span id="mydiv1" style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		SUPPERS
		</span>
	</td>  	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		FREE
		</span>
	</td> 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>38</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="38"/>
    	</xsl:call-template>         	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>39</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="39"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>40</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="40"/>
    	</xsl:call-template>  	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>41</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="41"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>42</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="42"/>
    	</xsl:call-template> 
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>43</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="43"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>44</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="44"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>45</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="45"/>
    	</xsl:call-template> 
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>46</td>
	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="46"/>
    	</xsl:call-template> 
</tr>
<tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;mso-rotate:90;'>
		<span id="mydiv1" style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		SUPPLEMENTS
		</span>
	</td>  	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		FREE
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>47</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="47"/>
    	</xsl:call-template>     	 	
 </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>48</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="48"/>
    	</xsl:call-template>     	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>49</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="49"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>50</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="50"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>51</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="51"/>
    	</xsl:call-template>   
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>52</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="52"/>
    	</xsl:call-template>   	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>53</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="53"/>
    	</xsl:call-template>   	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>54</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="54"/>
    	</xsl:call-template>  
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>55</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="55"/>
    	</xsl:call-template>   	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;border-right:none;border-left:none;text-align:left;font-size:8.0pt;'>TOTAL MEALS FREE</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>56</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="56"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;border-right:none;border-left:none;text-align:left;font-size:8.0pt;'>TOTAL MEALS REDUCED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>57</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="57"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:16.2pt;'>
  <td rowspan = "1" colspan="3" style='vertical-align:middle;border-right:none;border-left:none;text-align:left;font-size:8.0pt;'>TOTAL MEALS PAID</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>58</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="58"/>
    	</xsl:call-template> 	
  </tr>
  <tr style='mso-height-source:userset;height:25.5pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-bottom:none;border-right:none;border-top:2.0pt solid #c0c0c0;text-align:left;font-size:6.0pt;'>FORM FNS-44&#160;(10-86) Previous editions obsolete<br/>NDB Electronic Version</td>
	<td rowspan = "1" colspan="11" style='vertical-align:top;border-left:none;border-bottom:none;border-top:2.0pt solid #c0c0c0;border-right:none;text-align:right;font-size:6.0pt;'>
	Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		<br/>Page 2 of 2
    </td> 
 </tr>
</table>
</body>
</html>
</xsl:template>
<!--			 FormPartARow 						-->
	<xsl:template name="FormPartARow">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="3" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="3">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    </xsl:template>
    <!--			 FormPartBRow 						-->
	<xsl:template name="FormPartBRow">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="4" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="5">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	 
    <td rowspan = "1" colspan="2" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;border-top:none;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    
    </td>
    </xsl:template>
   <!--			 FormPartCRow 						-->
	<xsl:template name="FormPartCRow">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="4" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="3">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="3">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="1" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
   </td>
   </xsl:template>

   <!--			 FormPartE1Row(row22-58) 						-->
	<xsl:template name="FormPartE1Row">
	<xsl:param name="currRowNumber"/>
	<xsl:choose>
	<xsl:when test="$currRowNumber=22 or $currRowNumber=25 or $currRowNumber=28 or $currRowNumber=31 or $currRowNumber=34 or $currRowNumber=37 or $currRowNumber=40 or $currRowNumber=43 or $currRowNumber=46 or $currRowNumber=49 or $currRowNumber=52 or $currRowNumber > 54">
		<td rowspan = "1" colspan="4" >
			<xsl:attribute name="style">
			<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
			</xsl:attribute>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
		</td>
	</xsl:when>
	<xsl:otherwise>
		<td rowspan = "1" colspan="4" >
			<xsl:attribute name="style">
			<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
			</xsl:attribute>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
		</td>
	</xsl:otherwise>
    </xsl:choose>
    <xsl:choose>
    <xsl:when test="$currRowNumber=20 or $currRowNumber=21 or $currRowNumber=29 or $currRowNumber=30 or $currRowNumber=38 or $currRowNumber=39 or $currRowNumber=47 or $currRowNumber=48">
		<td rowspan = "1" colspan="5">
			<xsl:attribute name="style">
	    		<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
			</xsl:attribute>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
		</td>
	</xsl:when>
	<xsl:when test="$currRowNumber=22 or $currRowNumber=31 or $currRowNumber=40 or $currRowNumber=49 or $currRowNumber=56">
		<td rowspan = "1" colspan="5">
			<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
			</xsl:attribute>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
		</td>
	</xsl:when>
    <xsl:otherwise>
     <td rowspan = "1" colspan="5">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
	    </xsl:attribute>
    </td>
    </xsl:otherwise>
    </xsl:choose>
	<td rowspan = "1" colspan="2" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
   </td>
 </xsl:template>
  
 </xsl:stylesheet>