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
	margin:.5in .0in .25in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:landscape;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	}
tr
	{mso-height-source:userset;
	height:15.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:8pt;
	font-family:Arial, sans-serif;
	border:0.5pt solid #c0c0c0;
	padding:3pt;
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

<body>
<table width = "713pt" >
	<col style="width:170pt"/>
	<col style="width:67pt"/>
	<col style="width:67pt"/>
	<col style="width:70pt"/>
	<col style="width:67pt"/>
	<col style="width:67pt"/>
	<col style="width:67pt"/>
	<col style="width:67pt"/>
	<col style="width:67pt"/>
	
<tr style='height:10pt'>
	<td colspan='9' style='text-align:right;font-size:7pt;border:none;padding:1pt;'>FORM APPROVED OMB NO. 0584-0083</td>
</tr>
  <tr style='height:19pt'> 
    <td colspan="4" style='border:none;border-right:1.2pt solid;border-top:2pt solid;text-align:center;font-size:7pt;'>U.S. DEPARTMENT OF AGRICULTURE - FOOD AND CONSUMER SERVICE</td>
	<td colspan="5" style='border-right:none;border-top:2pt solid;'>A. STATE: <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
		<xsl:choose>
		<xsl:when test="/Submissions/Submission/Geographic/@Level='Agency'">
			,&#160;
		</xsl:when>
		<xsl:otherwise>
			&#160;
		</xsl:otherwise>
		</xsl:choose>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>&#160;
		<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'" ><xsl:value-of select="substring(/Submissions/Submission/Program/@ProgramId, 5, 5)"/></xsl:if></span>
	</td>
  </tr>
  <tr style='height:38pt'> 
	<td colspan="4" style='border:none;border-bottom:1.2pt solid;border-right:1.2pt solid;text-align:center;font-size:11pt;font-weight:bold;'>PROGRAM AND BUDGET SUMMARY STATEMENT<br/>PART B - PROGRAM ACTIVITY STATEMENT</td>
  	<td colspan="5" style='border-right:none;border-bottom:1.2pt solid;'>B. REPORTING PERIOD <span><I>(State's FY)</I></span><br/>&#160;&#160;&#160;&#160;
  	  	<xsl:choose>
		<xsl:when test="/Submissions/Submission/Geographic/@Level='Agency'">
			FY 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/Geographic/@Level='State'">
			FY 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/Geographic/@Level='Region'">
			FY 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/Geographic/@Level='US'">
			FY 
		</xsl:when>
		<xsl:otherwise>
			&#160;
		</xsl:otherwise>
		</xsl:choose>
  	<b><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></b> 
  		<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'" >
			, Revision <b><xsl:value-of select="//Revision"/></b>
		</xsl:if>
  	</td>
  </tr>
  <tr style='height:12pt'></tr>
  <tr style='height:24pt'> 
	<td rowspan="2" style='vertical-align:middle;font-weight:bold;font-size:9pt;'>C. CERTIFICATIONS</td>
    <td colspan="2" style='vertical-align:middle;font-weight:bold;text-align:center;'>(A) APPROVALS</td>
    <td colspan="2" style='vertical-align:middle;font-weight:bold;text-align:center;'>(B) DENIALS</td>
    <td colspan="2" style='vertical-align:middle;text-align:center;'><b>(C) OVERDUES</b><br/><span style='font-size:7pt;'>(STATE AGENCY CAUSED)</span></td>
  </tr>
  <tr style='height:20pt'> 
    <td style='vertical-align:middle;text-align:center;'>NA</td>
    <td style='vertical-align:middle;text-align:center;'>PA</td>
    <td style='vertical-align:middle;text-align:center;'>NA</td>
    <td style='vertical-align:middle;text-align:center;'>PA</td>
    <td style='vertical-align:middle;text-align:center;'>NA</td>
    <td style='vertical-align:middle;text-align:center;'>PA</td>
  </tr>
  <tr style='height:22pt'> 
    <td style='vertical-align:middle;'>1. INITIAL APPLICATIONS</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C1']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C1']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C1']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C1']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C1']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C1']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:22pt'> 
    <td style='vertical-align:middle;'>2. EXPEDITED SERVICE APPLICATIONS</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C2']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C2']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C2']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C2']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C2']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C2']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:22pt'> 
    <td style='vertical-align:middle;'>3. RECERTIFICATIONS</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C3']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C3']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C3']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C3']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C3']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C3']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:12pt'></tr>
  <tr style='height:28pt'> 
	<td style='vertical-align:bottom;font-weight:bold;font-size:9pt;'>D. FAIR HEARINGS</td>
    <td style='vertical-align:middle;font-weight:bold;text-align:center;'>(A) HEARINGS REQUESTED</td>
    <td style='vertical-align:middle;font-weight:bold;text-align:center;'>(B) HEARINGS HELD</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(C) DECISIONS UPHELD</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(D) DECISIONS REVERSED</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(E) DECISIONS OVERDUE</td>
  </tr>
  <tr style='height:24pt'> 
    <td style='vertical-align:middle;'>1. ACTIVITY</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='D1']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='D1']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='D1']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='D1']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='D1']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:12pt'></tr>
  <tr style='height:16pt'> 
	<td rowspan="2" style='vertical-align:middle;font-weight:bold;font-size:9pt;'>E. FRAUD INVESTIGATIONS</td>
    <td rowspan="2" style='vertical-align:middle;font-weight:bold;text-align:center;'>(A) REFERRED FOR INVEST.</td>
    <td colspan="2" style='vertical-align:middle;font-weight:bold;text-align:center;'>INVEST COMPLETED</td>
    <td rowspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;'>(D) PROGRAM DOLLARS</td>
    <td rowspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;'>(E) INVEST. PENDING</td>
    <td rowspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;'>(F) INVEST. CANCELED</td>
  </tr>
  <tr style='height:14pt'> 
	<td style='text-align:center;'>(B) NEGATIVE</td>
    <td style='text-align:center;'>(C) POSITIVE</td>
  </tr>
  <tr style='height:24pt'> 
    <td style='vertical-align:middle;'>1. PRE-CERTIFICATION</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E1']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E1']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E1']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E1']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E1']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E1']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:24pt'> 
    <td style='vertical-align:middle;'>2. POST-CERTIFICATION</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E2']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E2']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E2']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E2']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E2']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E2']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:12pt'></tr>
  <tr style='height:45pt'> 
	<td style='vertical-align:middle;font-weight:bold;font-size:9pt;'>F. DISQUALIFICATION HEARINGS &#38; PROSECUTIONS</td>
    <td style='vertical-align:middle;font-weight:bold;text-align:center;'>(A) CASES (PERSONS) REFERRED</td>
    <td style='vertical-align:middle;font-weight:bold;text-align:center;'>(B) CASES PURSUED</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(C) <span style='text-decoration:underline'>WAIVERS</span> DISQUALIFICA- TION CONSENT AGREEMENT</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(D) <span style='text-decoration:underline'>UPHELD</span> CONVICTIONS</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(E) ACTUALLY ACQUITTED</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(F) PROGRAM DOLLARS</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(G) PENDING DECISIONS</td>
    <td style='vertical-align:middle;text-align:center;font-weight:bold;'>(H) DECISIONS OVERDUE</td>
  </tr>
  <tr style='height:24pt'> 
    <td style='vertical-align:middle;'>1. ADMINISTRATIVE DISQUALIFICATION HEARING</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/></td>
	<td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/></td>
	<td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F1']/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='height:24pt'> 
    <td style='vertical-align:middle;'>2. PROSECUTIONS</td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F2']/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F2']/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F2']/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F2']/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F2']/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/></td>
    <td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F2']/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/></td>
	<td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F2']/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/></td>
	<td style='vertical-align:middle;text-align:center;background:silver;mso-pattern:auto none;'>&#160;</td>
  </tr>
  <tr style='height:12pt'></tr>
  <tr style='height:25pt'> 
	<td>DATE <br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/></span></td>
    <td colspan="4">SIGNATURE <span style='font-weight:bold;'></span></td>
    <td colspan="4">TITLE <span style='font-weight:bold;'></span></td>
  </tr>
  <tr style='height:25pt'> 
    <td colspan="1" style='border-bottom:2pt solid;'>STAMPED ON <br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/StampDate"/></span></td>
    <td colspan="4" style='border-bottom:2pt solid;'>LAST UPDATED BY <br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/></span></td>
    <td colspan="4" style='border-bottom:2pt solid;'>LAST UPDATED ON <br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span></td>
  </tr>
  <tr style='height:12.0pt'> 
    <td colspan="5" style='padding:1pt;border:none'>FORM FCS-366B (10-95)</td>
    <td colspan="4" style='padding:1pt;border:none;text-align:right'>
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 
	</td>
  </tr>
  <tr style='height:11.0pt'> 
    <td colspan="6" style='padding:1pt;border:none'>NDB Electronic Version</td>
    <td colspan="3" style='padding:1pt;border:none;text-align:right'>Page 1 of 1</td>
  </tr>
</table>
</body>
</html>

</xsl:template>
</xsl:stylesheet>
