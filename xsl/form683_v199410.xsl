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
<xsl:variable name = "showColNumber">20</xsl:variable> 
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
	{margin:.25in .0in .25in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:524.2pt}
tr
	{mso-height-source:userset;
	height:14.2pt}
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
  &lt;x:FitToPage/>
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
      &lt;x:FitToPage/>
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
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
<col style="mso-width-source:userset;width:76.5pt"/>
<col style="mso-width-source:userset;width:113.3pt"/>
<col style="mso-width-source:userset;width:34.0pt"/>
<col style="mso-width-source:userset;width:36.8pt"/>
<col style="mso-width-source:userset;width:14.2pt"/>
<col style="mso-width-source:userset;width:48.2pt"/>
<col style="mso-width-source:userset;width:34.0pt"/>
<col style="mso-width-source:userset;width:31.2pt"/>
<col style="mso-width-source:userset;width:31.2pt"/>
<col style="mso-width-source:userset;width:19.8pt"/>
<col style="mso-width-source:userset;width:85.0pt"/>

  <tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">OMB APPROVED NO. 0584-0447</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="11" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:15pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'> 
      <div align="center">WIC FARMERS' MARKET NUTRITION PROGRAM (FMNP)</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:10pt;border-left:none;border-right:none;border-top:none;'> 
      <div align="center">ANNUAL FINANCIAL REPORT</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:70.0pt;padding:0pt;'> 
    <td colspan="11" style='text-align:justify;border-top: 1.2pt solid;border-left:none;border-right:none;font-weight:bold;'> 
      Public reporting burden for this collection of information is estimated to average 6.5 hours per response. Including the 
      time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and completing
      and reviewing the collection of information. Send comments regarding this burden estimate or any other aspect of this 
      collection of information, including suggestion for reducing this burden to the Department of Agriculture, Clearance
      Officer, OIRM, Room 404-w, Washington, D.C., 20260 and to the Office of information and Regulatory Affairs,
      Office of Management and Budget, Washington, D.C. 20603.
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;font-weight:bold;'> 
      <div align="center">PART A - HEADING</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:32.7pt;'> 
    <td colspan="3" style='border-left:none;'>1. FEDERAL AGENCY AND ORGANIZATIONAL ELEMENT <br/>
    &#160;&#160;&#160;&#160;TO WHICH REPORT IS SUBMITTED <br/>
    <b>&#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA </b> 
    </td>
    <td colspan="8" style='border-right:none;'>2. STATE 7-DIGIT AGENCY CODE # <br/><br/>
    	<span style='mso-number-format:general;text-align:left;font-weight:bold;'>
    		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
    	</span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.2pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none;'>3. STATE AGENCY NAME AND ADDRESS 
    	
    </td>
    <td colspan="5" style='border-bottom:none;'>4. BASIS </td>
    <td colspan="3" style='border-right:none;border-bottom:none;'>5. REPORT YEAR    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="3" style='font-weight:bold;border-left:none;border-top:none;font-size:7pt;'>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
    &#160; <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>    
    <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State) > 0" >
		, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
	</xsl:if>
    <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
		, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
	</xsl:if>
    </td>
    <td colspan="3" style='text-align:center;border-top:none;border-right:none;'>___ CASH </td>
    <td colspan="2" style='border-top:none;border-left:none;'>___ ACCRUAL </td>
    <td colspan="3" style='border-right:none;border-top:none;'>
    	  &#160;&#160;&#160;&#160;<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0" >FY </xsl:if>
	<b><xsl:value-of select="substring(/Submissions/Submission/Time[1]/ForCYMonth/@CYMonth,1,4)"/></b>
	<xsl:if test="string-length(//Submissions/Submission/Revision) > 0" >, Revision  </xsl:if>
		<b><xsl:value-of select="/Submissions/Submission/Revision"/></b> <br/>
        &#160;&#160;&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></b>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART B - ANALYSIS OF REPORT YEAR PROGRAM ACTIVITY</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="6" style='text-align:center;font-weight:bold;border-right:none;'>COST CATEGORY</td>
  </tr>
  <tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="5" style='text-align:center;border-left:none;border-top:none;font-weight:bold;'>TRANSACTION</td>
    <td colspan="2" style='text-align:center;font-weight:bold;'>(A)<br/>FOOD</td>
    <td colspan="3" style='text-align:center;font-weight:bold;'>(B)<br/>ADMIN.</td>
    <td colspan="1" style='text-align:center;font-weight:bold;border-right:none;'>(C)<br/>TOTAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>6. FORMULA GRANT</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="5" style='border-left:none;'>7. PRIOR YEAR SPENDING OPTIONS:<br/> &#160;&#160;&#160;&#160;a. SPEND FORWARD FROM PRIOR YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>    	
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>    	
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>&#160;&#160;&#160;&#160;b. BACKSPEND TO PRIOR YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7b']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='7b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>8. SUBTOTAL (6 PLUS 7)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="5" style='border-left:none;'>9. GROSS OUTLAYS AND UNLIQUIDATED OBLIGATIONS FOR <br/>&#160;&#160;&#160; REPORT YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>10. PROGRAM INCOME</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>11. NET OUTLAYS (9 MINUS 10)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>12. RECIPIENT'S SHARE OF NET OUTLAYS</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>13. FEDERAL PROGRAM OUTLAYS (11 MINUS 12)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>14. BALANCE (8 MINUS 13)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='14']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="5" style='border-left:none;'>15. CURRENT YEAR SPENDING OPTIONS:<br/> &#160;&#160;&#160;&#160;a. SPEND FORWARD TO FOLLOWING YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>&#160;&#160;&#160;&#160;b. BACKSPEND FROM FOLLOWING YEAR</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15b']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="5" style='border-left:none;'>16. RESULTS OF REPORT YEAR PROGRAM OPERATIONS <br/>&#160;&#160;&#160;&#160; (14 PLUS 15a or 15b)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='16']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART C - STATUS OF GRANT AWARD</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="5" style='border-left:none;'>17. FEDERAL OUTLAYS AGAINST THE FORMULA GRANT: <br/> &#160;&#160;&#160;&#160;a. FOR REPORT YEAR OUTLAYS</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>&#160;&#160;&#160;&#160;b. FOR OUTLAYS OF PRIOR YEAR (BACKSPENT)</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17b']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>&#160;&#160;&#160;&#160;c. FOR OUTLAYS OF FOLLOWING YEAR (SPENT FORWARD)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17c']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17c']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17c']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>&#160;&#160;&#160;&#160;d. TOTAL FEDERAL OUTLAYS (SUM OF a THRU c)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17d']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17d']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17d']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.0pt;'> 
    <td colspan="5" style='border-left:none;'>18. FEDERAL UNLIQUIDATED OBLIGATIONS AGAINST THE <br/>&#160;&#160;&#160;&#160;&#160; FORMULA GRANT</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='18']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:22pt;'> 
    <td colspan="5" style='border-left:none;'>19. FEDERAL OUTLAYS AND UNLIQUIDATED OBLIGATIONS <br/>&#160;&#160;&#160;&#160; (17(d) plus 18)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;'> 
    <td colspan="5" style='border-left:none;'>20. FEDERAL FUNDS TO BE RECOVERED (6 MINUS 19)</td>
    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1" style='text-align:right;vertical-align:bottom;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td rowspan="3" colspan="1" style='vertical-align:middle;border-left:none;'>21. INDIRECT<br/>&#160;&#160;&#160;&#160;&#160; EXPENSE</td>
    <td colspan="10" style='border-right:none;border-bottom:none;'>a. TYPE OF RATE (place "X" in appropriate box)</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='text-align:center;border-top:none;border-right:none;'>___ Provisional</td>
    <td colspan="4" style='text-align:center;border-top:none;border-left:none;border-right:none;'>___ Predetermined</td>
    <td colspan="2" style='text-align:center;border-top:none;border-left:none;border-right:none;'>___ Final</td>
    <td colspan="3" style='text-align:center;border-top:none;border-left:none;border-right:none;'>___ Fixed</td>
  </tr>
  <tr style='mso-height-source:userset;height:20.3pt;'> 
    <td colspan="1" style='text-align:left;'>b. RATE</td>
    <td colspan="4" style='text-align:left;'>c. BASE</td>
    <td colspan="4" style='text-align:left;'>d. TOTAL AMOUNT</td>
    <td colspan="1" style='text-align:left;border-right:none;'>e. FEDERAL SHARE</td>
  </tr>
  <tr style='mso-height-source:userset;height:12pt;font-weight:bold;'> 
    <td colspan="11" style='font-size:9pt;border-left:none;border-right:none;'> 
      <div align="center">PART D - OTHER</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="11" style='border-left:none;border-right:none;'> 
    REMARKS <br/>
    &#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="4" style='text-align:left;border-left:none;border-bottom:none;'>CERTIFICATION:</td>
    <td colspan="7" style='border-right:none;'>TYPED NAME AND TITLE OF CERTIFYING OFFICIAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td rowspan ="2" colspan="4" style='text-align:left;border-left:none;border-top:none;'>
    I CERTIFY TO THE BEST OF MY KNOWLEDGE AND BELIEF THAT THIS REPORT IS CORRECT. AND THAT ALL OUTLAYS AND
    UNLIQUIDATED OBLIGATIONS ARE FOR THE PURPOSES SET FORTH IN THE AWARD DOCUMENT.
    </td>
    <td colspan="7" style='border-right:none;'>SIGNATURE</td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="5" style='text-align:left;'>TELEPHONE NUMBER</td>
    <td colspan="2" style='border-right:none;'>DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:24pt;'> 
    <td colspan="4" style='border-left:none;'>STAMP DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="5" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="2" style='border-right:none;'>LAST UPDATED ON
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;padding:0pt;vertical-align:bottom;'> 
    <td colspan="4" style='border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-683 (10-94)</td>
    <td colspan="7" style='border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'> 
    <td colspan="4" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="7" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>
  
</table>

</body>
</html>

</xsl:template>
</xsl:stylesheet>