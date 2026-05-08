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

<xsl:decimal-format name="number" decimal-separator='.' grouping-separator=',' NaN='&#160;'/>


<xsl:variable name = "showColNumber">4</xsl:variable> 

<xsl:template match='/'>

<html xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:x="urn:schemas-microsoft-com:office:excel"
xmlns="http://www.w3.org/TR/REC-html40">

<head>
<meta http-equiv="Content-Type" content="text/html; charset=UTF-8"/>
<meta name="ProgId" content="Excel.Sheet"/>
<xsl:text disable-output-escaping="yes">
&lt;style>
&lt;
@page
	{mso-header-data:&amp;RPage &amp;P of &amp;N;
	margin:.5in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;
	}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:554.5pt}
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
	vertical-align:top;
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
  &lt;x:Name>Page&lt;/x:Name>
     &lt;x:WorksheetOptions>
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
      &lt;x:Scale>88&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>27&lt;/x:Row>
      &lt;/x:RowBreak>
      
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
  &lt;x:Print>
   &lt;x:ValidPrinterInfo/>
   &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
   &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
  &lt;/x:Print>
  &lt;x:Selected/>
  &lt;x:DoNotDisplayGridlines/>
 &lt;/x:WorksheetOptions>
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
      &lt;x:Scale>88&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>29&lt;/x:Row>
      &lt;/x:RowBreak>
      
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
    
    <!--&lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$1:$G$49&lt;/x:Formula>
 &lt;/x:ExcelName>-->
   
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
<col style="mso-width-source:userset;width:23pt"/>
<col style="mso-width-source:userset;width:90.5pt"/>
<col style="mso-width-source:userset;width:25pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:52pt"/>
<col style="mso-width-source:userset;width:52pt"/>

<tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'>
<td colspan="11"  style='border-left:none;border-right:none;text-align:right;border-top:none;font-size:6pt;border-bottom:none;padding-bottom:0pt;vertical-align:justify;'>
FORM APPROVED OMB. No. 0584-0057
</td>
</tr>

<tr style='mso-height-source:userset;height:58pt;'>
<td colspan="4"  style='border-top:2.0pt solid;vertical-align:top;text-align:center;
border-BOTTOM:none;border-left:none;font-size:9pt;'>
U.S. DEPARTMENT OF AGRICULTURE<br/><span style='font-weight:normal'>FOOD AND NUTRITION SERVICE</span>
</td>
<td colspan="4"  style='border-top:2.0pt solid;vertical-align:top;text-align:left;border-bottom:none;
border-left:none;'>
1. STATE AGENCY<br/>&#160;&#160;&#160;   
<span style='font-weight:bold;'>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
</span>
<br/>&#160;&#160;&#160;    <span style='font-weight:bold;'>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
</span>
<br/>&#160;&#160;&#160;    <span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/></span>
<br/>&#160;&#160;&#160;    <span style='font-weight:bold;'><xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City) &gt; 0"><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>,&#160;</xsl:if></span> 
<span style='font-weight:bold;'><xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State) > 0"><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/> - </xsl:if></span>
<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/></span>
</td>
<xsl:variable name="test" select="/Submissions/Submission/SubmissionType/@SubmissionTypeId"/>
  
  <xsl:choose>
  <xsl:when test="$test='30D'">
<td colspan="3"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;border-bottom:none;
border-left:none;'>
4A. TYPE OF SUBMISSION
<br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("x" ONE)</span>
<br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span> 30 - Day,&#160;  Revision <span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
<br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  ___&#160;  60 - Day 
<br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  ___&#160;  90 - Day
<br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  ___&#160;  Closeout
</td>
  </xsl:when>
  <xsl:when test="$test='60D'">
<td colspan="3"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;border-bottom:none;
border-left:none;'>
4A. TYPE OF SUBMISSION
<br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("x" ONE)</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  ___&#160;  30 - Day</span>
<br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;  60 - Day, Revision <span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span> 
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  ___&#160;  90 - Day</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  ___&#160;  Closeout</span>
   </td>
  </xsl:when>
 <xsl:when test="$test='90D'">
  <td colspan="3"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;border-bottom:none;
border-left:none;'>
4A. TYPE OF SUBMISSION
<br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("x" ONE)</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  ___&#160;  30 - Day</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  ___&#160;  60 - Day </span>
<br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;  90 - Day, Revision <span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span> 
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  ___&#160;  Closeout</span>
  </td>
  </xsl:when>
  <xsl:when test="$test='CLOSE'">
  <td colspan="3"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;border-bottom:none;
border-left:none;'>
4A. TYPE OF SUBMISSION
<br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("x" ONE)</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A.&#160;  ___&#160;  30 - Day</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      B.&#160;  ___&#160;  60 - Day </span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      C.&#160;  ___&#160;  90 - Day</span>
<br/><br/>&#160;&#160;&#160;&#160;&#160;&#160;      D.&#160;  <span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;  Closeout, Revision <span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span> 
  </td>
  </xsl:when>
    <xsl:otherwise>
  <td colspan="3"  rowspan="2" style='border-top:2.0pt solid;vertical-align:top;border-right:none;border-bottom:none;
border-left:none;'>
4A. TYPE OF SUBMISSION
<br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      ("x" ONE)</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      A. __&#160;  30 - Day</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      B. __&#160;  60 - Day (Optional)</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      C. __&#160;  90 - Day</span>
<br/><br/><span style='text-align:left'>&#160;&#160;&#160;&#160;&#160;&#160;      D. __&#160;  Closeout</span>
</td>
  </xsl:otherwise>
  </xsl:choose>
</tr>

<tr style='mso-height-source:userset;height:58pt;'>
<td colspan="4" rowspan="1" style='border-top:none;text-align:left;vertical-align:top;
border-BOTTOM:none;border-left:none;'>
<span style='font-size:11pt;font-weight:bold'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;           REPORT OF THE <br/>&#160;&#160;&#160;&#160;    SUMMER FOOD SERVICE <br/>&#160;&#160;&#160;   PROGRAM FOR CHILDREN</span>
</td>
<td colspan="4" rowspan="1" style='text-align:left;border-BOTTOM:none;border-left:none;vertical-align:top;'>
2. CALENDAR YEAR<br/><br/>
<span style='font-weight:bold;'>&#160;&#160;&#160;   
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@CalendarYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@CalendarYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CalendarYear)"/>
</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:58pt;'>
<td colspan="4" rowspan="1" style='border-top:none;text-align:left;vertical-align:top;
border-left:none;'>
State Agency:&#160;  Submit report according to the instructions 30,60, and 90 days following
the month being reported. 
</td>
<td colspan="4" rowspan="1" style='vertical-align:top;border-left:none;'>
3. MONTH<br/><br/>
<span style='font-weight:bold;'>&#160;&#160;&#160;   
<xsl:value-of select = "substring-before(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@Description,' ')"/>
<xsl:value-of select = "substring-before(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@Description,' ')"/>
<xsl:value-of select = "substring-before(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description,' ')"/>
</span>
</td>
<td colspan="3"  style='text-align:left;border-right:none;border-top:none;'>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="11"  style='text-align:center;
border-left:none;border-right:none;vertical-align:middle;font-weight:bold;font-size:9pt;'>
PART A - MEALS SERVED
</td>
</tr>

<tr style='mso-height-source:userset;height:32pt;'>
<td colspan="3" rowspan="2" style='font-weight:bold;text-align:center;border-right:none;
border-left:none;font-size:9pt;vertical-align:middle;border-bottom:none;'>
MEAL TYPE
</td>
<td colspan="8" rowspan="1" style='vertical-align:middle;text-align:CENTER;font-weight:bold;font-size:9pt;border-right:none;'>
TOTAL MEALS - ALL SPONSORS<br/><span style='font-weight:normal'>Report every month</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:27pt;'>
<!--<td colspan="3" rowspan="1" style='text-align:left;border-top:none;border-left:none;border-right:none;'>
</td>-->
<td colspan="4" rowspan="1" style='text-align:center'>
SELF-PREP/RURAL SITES<br/>(A)
</td>
<td colspan="4" rowspan="1" style='text-align:center;border-right:none;'>
OTHER SITES<br/>(B)
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:40pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
BREAKFASTS&#160;&#160;  
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
5.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>

</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
6.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
7.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Lunches-->
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:40pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
LUNCHES&#160;&#160;&#160; 
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
8.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
9.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
10.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Suppers-->
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:20pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
SUPPERS&#160;&#160;&#160;   
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
11.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
12.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
13.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Supplements-->
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:40pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
SUPPLEMENTS
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
14.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
15.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
16.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Total-->
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:20pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
TOTAL&#160;&#160;&#160;&#160;&#160;     
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
17.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
18.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
19.   
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="4" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="11"  style='text-align:left;border-left:none;vertical-align:middle;border-right:none;'>
I CERTIFY that this report is true and correct to the best of my knowledge and belief.
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="5"  style='text-align:left;border-left:none;vertical-align:top;'>
20. SIGNATURE
</td>
<td colspan="4"  style='text-align:left;border-left:none;vertical-align:top;'>
21. TITLE
</td>
<td colspan="2"  style='text-align:left;border-left:none;border-right:none;vertical-align:top;'>
22. DATE SIGNED<br/><span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
&#160;&#160;&#160;&#160;&#160;      <xsl:value-of select="/Submissions/Submission/SignDate"/>
</span></td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="5"  style='text-align:left;border-left:none;vertical-align:top;'>
</td>
<td colspan="6"  style='text-align:left;border-left:none;border-right:none;vertical-align:top;'>
23. ADMINISTERING AGENCY<br/>
&#160;&#160;&#160;&#160;&#160;     <span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Agency/@Name"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:30pt;'>
<td colspan="3" rowspan="1" style='vertical-align:top;text-align:left;border-left:none;border-right:none;border-bottom:2.0pt solid;'>
STAMP DATE<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'><xsl:value-of select="/Submissions/Submission/StampDate"/></span>
</td>
<td colspan="4" rowspan="1" style='vertical-align:top;text-align:left;border-right:none;border-bottom:2.0pt solid;'>
LAST UPDATED BY<br/>
<span style='font-weight:bold;'><xsl:value-of select="(/Submissions/Submission/LastUpdateUser/@UserId)"/></span>
</td>
<td colspan="4" rowspan="1" style='vertical-align:top;text-align:left;border-right:none;border-bottom:2.0pt solid;'>
LAST UPDATED ON<br/>
<span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span>
</td>
</tr>

<tr style='mso-height-source:userset;height:26pt;'>
<td  colspan="4"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;'>
FORM FNS - 418 (05-84) Previous editions obsolete<br/>NDB Electronic Version
</td>
<td   colspan="5"  style='border-bottom:none;padding-top:0pt;text-align:LEFT;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;border-top:none;'>
No further monies or other benefits may be paid out under these programs unless this report is completed and filed as requested by existing regulations (7 C.F.R 225)
</td>
<td  colspan="2" style='vertical-align:top;padding-top:0pt;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 
<br/>Page 1 of 2
</td>
</tr>


<tr style='mso-height-source:userset;height:20pt;page-break-before: always; '> 
<td colspan="11" style='border:none;'></td>
</tr>
<tr style='mso-height-source:userset;height:20pt;page-break-before: always; '> 
<td colspan="11" style='border:none;'></td>
</tr>
<tr style='mso-height-source:userset;height:20pt;page-break-before: always; '> 
<td colspan="11" style='border:none;'></td>
</tr>
<!--Part B-->
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="11"  style='text-align:center;
border-left:none;border-right:none;vertical-align:middle;font-weight:bold;font-size:10pt;'>
PART B - MEALS SERVED<br/><span style='font-weight:normal;font-style:italic;'>(Complete according to instructions for May - September)</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:16pt;'>
<td colspan="3" rowspan="2" style='font-weight:bold;text-align:center;border-right:none;
border-left:none;font-size:9pt;vertical-align:middle;border-bottom:none;'>
MEAL TYPE
</td>
<td colspan="2" rowspan="1" style='text-align:CENTER;font-weight:bold;font-size:9pt;'>
SCHOOL SPONSORS
</td>
<td colspan="2" rowspan="1" style='text-align:CENTER;font-weight:bold;font-size:9pt;'>
GOV'T SPONSORS
</td>
<td colspan="2" rowspan="1" style='text-align:CENTER;border-right:none;font-weight:bold;font-size:9pt;'>
RESIDENTIAL CAMPS
</td>
<td colspan="2" rowspan="1" style='text-align:CENTER;border-right:none;font-weight:bold;font-size:9pt;'>
TOTAL
</td>
</tr>

<tr style='mso-height-source:userset;height:45pt;'>
<td colspan="1" rowspan="1" style='text-align:center;font-weight:bold;'>
SELF-PREP/<br/>RURAL SITES<br/><span style='vertical-align:bottom'>(A)</span>
</td>
<td colspan="1" rowspan="1" style='text-align:center;border-right:none;font-weight:bold;'>
OTHER SITES<br/><br/>(B)
</td>
<td colspan="1" rowspan="1" style='text-align:center;font-weight:bold;'>
SELF-PREP/<br/>RURAL SITES<br/>(C)
</td>
<td colspan="1" rowspan="1" style='text-align:center;border-right:none;font-weight:bold;'>
OTHER SITES<br/><br/>(D)
</td>
<td colspan="1" rowspan="1" style='text-align:center;font-weight:bold;'>
SELF-PREP/<br/>RURAL SITES<br/>(E)
</td>
<td colspan="1" rowspan="1" style='text-align:center;border-right:none;font-weight:bold;'>
OTHER SITES<br/><br/>(F)
</td>
<td colspan="1" rowspan="1" style='text-align:center;vertical-align:top;font-weight:bold;'>
SELF-PREP/<br/>RURAL SITES<br/>(G)
</td>
<td colspan="1" rowspan="1" style='text-align:center;border-right:none;vertical-align:top;font-weight:bold;'>
OTHER SITES<br/><br/>(H)
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:40pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
BREAKFASTS&#160;&#160;  
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
24.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='24']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
25.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='25']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
26.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;
vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;
vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;
vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='26']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Lunches-->
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:40pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
LUNCHES&#160;&#160;&#160; 
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
27.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='27']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
28.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='28']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
29.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='29']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Suppers-->
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:20pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
SUPPERS&#160;&#160;&#160;   
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
30.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='30']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
31.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;
border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='31']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
32.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;
vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='32']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Supplements-->
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:40pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
SUPPLEMENTS
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
33.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='33']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
34.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='34']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
35.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;
vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;
vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='35']/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
</td>
</tr>

<!--Total-->
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="3" style='mso-rotate:90;BORDER-LEFT:NONE;font-weight:bold;'>
<span id ="mydiv1" style="width:10pt;height:20pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
TOTAL&#160;&#160;&#160;&#160;&#160;     
</span>
</td>
<td colspan="1" rowspan="1" style='text-align:left;BORDER-LEFT:NONE;border-right:none;vertical-align:middle;'>
ACTUAL     
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
36.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='36']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='36']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
ESTIMATED    
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;BORDER-LEFT:NONE;'>
37.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
border-left:none;vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;font-weight:bold;color:blue;background:silver;mso-pattern:auto none;
vertical-align:middle;border-bottom:none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='37']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;border-bottom:none;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='37']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:21pt;'>
<td colspan="1" rowspan="1" style='text-align:left;vertical-align:middle;BORDER-LEFT:NONE;border-right:none;'>
TOTAL   
</td>
<td colspan="1" rowspan="1" style='text-align:right;BORDER-LEFT:NONE;vertical-align:middle;'>
38.   
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;border-left:none;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;background:silver;mso-pattern:auto none;'>
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='38']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="1" rowspan="1" style='text-align:right;vertical-align:middle;border-right:none;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='38']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="11"  style='text-align:center;
border-left:none;border-right:none;vertical-align:middle;font-weight:bold;font-size:10pt;'>
PART C - PARTICIPATION<br/><span style='font-weight:normal;font-style:italic;'>(Complete for July Only)</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="3" style='border-left:none;border-bottom:none;'>
</td>
<td colspan="2" style='text-align:center;font-weight:bold'>
<span style='font-weight:bold'>SCHOOL SPONSORS</span><br/>(A)
</td>
<td colspan="2" style='text-align:center;font-weight:bold'>
<span style='font-weight:bold'>GOV'T SPONSORS</span><br/>(B)
</td>
<td colspan="2" style='text-align:center;font-weight:bold'>
<span style='font-weight:bold'>RES. CAMP SPONSORS</span><br/>(C)
</td>
<td colspan="2" style='text-align:center;border-right:none;font-weight:bold'>
<span style='font-weight:bold'>TOTAL</span><br/>(D)
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="3" style='border-left:none;border-bottom:none;'>
39. NO. OF SPONSORS
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='39']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='39']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='39']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;border-right:none;;vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='39']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="3" style='border-left:none;border-bottom:none;'>
40. NO. OF SITES
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='40']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='40']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='40']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;border-right:none;vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='40']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="3" style='border-left:none;'>
41. ADA OF SPONSORS<br/>&#160;&#160;&#160;&#160;&#160;     REPORTED ON #39
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='41']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='41']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;vertical-align:middle;color:blue;font-weight:bold'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='41']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
</td>
<td colspan="2" style='text-align:right;border-right:none;vertical-align:middle;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='41']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
</td>
</tr>


<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="11"  style='text-align:center;
border-left:none;border-right:none;vertical-align:middle;font-weight:bold;font-size:10pt;'>
PART D - COMMODITIES<br/><span style='font-weight:normal;font-style:italic;'>(Complete for 90-Day report for last operating month)</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="10"  style='text-align:left;border-left:none;vertical-align:middle;'>
42. TOTAL ACTUAL MEALS (All Types) SERVED BY SPONSORS ELIGIBLE TO RECEIVE USDA DONATED COMMODITIES
</td>
<td colspan="1"  style='text-align:right;border-left:none;border-right:none;vertical-align:middle;font-weight:bold;color:blue;'>
<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='42']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:40pt;'>
<td colspan="11"  style='text-align:left;border-bottom-width:2pt;border-left:none;vertical-align:top;border-right:none;'>
43. REMARKS<br/>&#160;&#160;&#160;&#160;&#160;     <xsl:value-of select = "/Submissions/Submission/Remarks"/>
</td>
</tr>

<tr style='mso-height-source:userset;height:26pt;'>
<td  colspan="4"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;'>
FORM FNS - 418 (05-84) Previous editions obsolete<br/>NDB Electronic Version
</td>
<td   colspan="5"  style='border-bottom:none;padding-top:0pt;text-align:LEFT;vertical-align:top;font-size:6pt;border-right:none;
border-left:none;border-top:none;'>
No further monies or other benefits may be paid out under these programs unless this report is completed and filed as requested by existing regulations (7 C.F.R 225)
</td>
<td  colspan="2" style='vertical-align:top;padding-top:0pt;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 
<br/>Page 2 of 2
</td>
</tr>

</table>
</body>
</html>
</xsl:template>
</xsl:stylesheet>





