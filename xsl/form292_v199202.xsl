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

<xsl:variable name="Page1RowsFor5">6</xsl:variable>

<xsl:variable name="Page1RowsFor13">12</xsl:variable>

<xsl:variable name="Page2RowsFor5">30</xsl:variable>

<xsl:variable name="Page2RowsFor13">29</xsl:variable>

<xsl:variable name="HeaderRowsPage1">27</xsl:variable>

<xsl:variable name="HeaderRowsPage2">12</xsl:variable>

<xsl:variable name="FooterRows">6</xsl:variable>

<xsl:variable name="totalRow5">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@RowNumber=5])" />
</xsl:variable>

<xsl:variable name="totalRow13">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@RowNumber=13])" />
</xsl:variable>

<xsl:variable name="totalHousehold">
	<xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=13]/Column[@ColumnOrder = 1]/@Value)" />
</xsl:variable>

<xsl:variable name="totalPerson">
	<xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=13]/Column[@ColumnOrder = 2]/@Value)" />
</xsl:variable>

<xsl:variable name="totalCertifiedPerson">
	<xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=13]/Column[@ColumnOrder = 3]/@Value)" />
</xsl:variable>

<xsl:variable name="totalNumberPerson5">
	<xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=5]/Column[@ColumnOrder = 1]/@Value)" />
</xsl:variable>

<xsl:variable name="programId">
	<xsl:value-of select="Submissions/Program/@ProgramId" />
</xsl:variable>

<xsl:variable name="totalPage">
	<xsl:choose>
		<xsl:when test="$totalRow13 &gt; $Page1RowsFor13">
			<xsl:value-of select="ceiling(($totalRow13 - $Page1RowsFor13) div $Page2RowsFor13) + 1" />
		</xsl:when>
		<xsl:when test="$totalRow5 &gt; $Page1RowsFor5">
			<xsl:value-of select="ceiling(($totalRow5 - $Page1RowsFor5) div $Page2RowsFor5) + 1" />
		</xsl:when>	
		<xsl:otherwise>
			<xsl:value-of select="1" />
		</xsl:otherwise>
	</xsl:choose>
</xsl:variable>

<xsl:variable name="totalEmptyRow13">
	<xsl:choose>
	<xsl:when test="$totalRow13 &gt; $Page1RowsFor13">
		<xsl:value-of select="$Page2RowsFor13 - (($totalRow13 - $Page1RowsFor13) mod $Page2RowsFor13)" />
	</xsl:when>	
	<xsl:otherwise>
		<xsl:value-of select="$Page1RowsFor13 - ($totalRow13 mod $Page1RowsFor13)" />
	</xsl:otherwise>
	</xsl:choose>
</xsl:variable>

<xsl:variable name="totalEmptyRow5">
	<xsl:choose>
	<xsl:when test="$totalRow5 &gt; $Page1RowsFor5">
		<xsl:value-of select="$Page2RowsFor5 - (($totalRow5 - $Page1RowsFor5) mod $Page2RowsFor5)" />
	</xsl:when>	
	<xsl:otherwise>
		<xsl:value-of select="$Page1RowsFor5 - ($totalRow5 mod $Page1RowsFor5)" />
	</xsl:otherwise>
	</xsl:choose>
</xsl:variable>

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
	margin:.5in .5in .5in .5in;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;
	}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:0pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:536.5pt}
tr
	{mso-height-source:auto;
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
	padding:3pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	mso-number-format:"\#\,\#\#0";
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
      
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
       
       &lt;x:Scale>73&lt;/x:Scale>
       
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     
     </xsl:text>
		<xsl:call-template name="ExcelPageBreaks">
			<xsl:with-param name="currPageNumber" select="1" />
		</xsl:call-template>
	<xsl:text disable-output-escaping="yes">
     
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

<col style="mso-width-source:userset;width:106pt"/>
<col style="mso-width-source:userset;width:53pt"/>
<col style="mso-width-source:userset;width:116pt"/>
<col style="mso-width-source:userset;width:37pt"/>
<col style="mso-width-source:userset;width:47pt"/>
<col style="mso-width-source:userset;width:94pt"/>
<col style="mso-width-source:userset;width:47pt"/>
<col style="mso-width-source:userset;width:47pt"/>
<col style="mso-width-source:userset;width:94pt"/>

<xsl:call-template name="header" />


<tr style='mso-height-source:userset;height:23pt;'>
<td colspan="3"  style='vertical-align:middle;text-align:left;font-size:8pt;border-bottom:none;'>
5. TOTAL NUMBER OF PERSONS RECEIVING COMMODITIES, BY COUNTY
</td>
<td colspan="6" rowspan="5" style='vertical-align:top;text-align:left;font-size:8pt;border-bottom:none;'>
6. BRIEF DESCRIPTION OF AREA AFFECTED <span style='font-style:italic;font-size:8pt'>(Give name of counties, cities, towns etc., located within geographical area of disaster.)</span>
<br/> <br/>
&#160;&#160;&#160;&#160;<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='6']/Column[@ColumnOrder='1']/@TextValue"/></span>
</td>

</tr>
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="2"  style='vertical-align:middle;text-align:center;font-weight:bold;font-size:8pt;border-bottom:none;'>
COUNTY
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:8pt;border-bottom:none;'>
TOTAL NO. PERSONS
</td>
</tr>



<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="2"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='1']/@LookupId"/></span>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='1']/Column/@Value"/></span>
</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="2"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='2']/@LookupId"/></span>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='2']/Column/@Value"/></span>
</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="2"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='3']/@LookupId"/></span>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='3']/Column/@Value"/></span>
</td>
</tr>



<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="2"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='4']/@LookupId"/></span>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='4']/Column/@Value"/></span>
</td>
<td colspan="6" rowspan="2" style='text-align:left;font-size:9pt;border-bottom:none;'>
7. TYPE OF REPORT (Indicate by an "X")<br/>
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value = 1">
&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>
INTERIM REPORT&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
__ FINAL REPORT
</xsl:when>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value = 2">
&#160;&#160;&#160;&#160;
__ INTERIM REPORT&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>
FINAL REPORT
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ INTERIM REPORT&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
__ FINAL REPORT
</xsl:otherwise>      
</xsl:choose> 
</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="2"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='5']/@LookupId"/></span>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='5']/Column/@Value"/></span>
</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="2"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='6']/@LookupId"/></span>
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
<span style='font-weight:bold;color:blue;'><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder='6']/Column/@Value"/></span>
</td>
<td colspan="6" rowspan="2" style='text-align:left;font-size:9pt;border-bottom:none;'>
8. TYPE OF FEEDING <span style='font-style:italic;'> (Indicate by "X")</span><br/>
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value = 1">
&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>
CENTRAL FEEDING&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
__ FAMILIES IN HOMES
</xsl:when>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='8']/Column[@ColumnOrder='1']/@Value = 2">
&#160;&#160;&#160;&#160;
__ CENTRAL FEEDING&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>
FAMILIES IN HOMES
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ CENTRAL FEEDING&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
__ FAMILIES IN HOMES
</xsl:otherwise>      
</xsl:choose> 
</td>
</tr>

<xsl:call-template name="columnFooter5FirstPage" />


<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="3"  style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
9. TYPE OF DISASTER 
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='9a']/Column[@ColumnOrder='1']/@Value = 1">
<div style='font-style:italic;'>(Presidential Declaration    
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;YES&#160;&#160;&#160;&#160;__ NO)
 </div>
</xsl:when>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='9a']/Column[@ColumnOrder='1']/@Value = -1">
<div style='font-style:italic;'>(Presidential Declaration    __ YES        
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>NO)
 </div>
</xsl:when>
<xsl:otherwise>
<div style='font-style:italic;'>(Presidential Declaration    __ YES    __ NO)</div>
</xsl:otherwise>      
</xsl:choose> 
</td>
<td colspan="6" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
10. NAME OF AGENCY(S) ISSUING COUPON/COMMODITIES TO RECIPIENTS
</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="3"  style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;border-top:none;'>
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='9b']/Column[@ColumnOrder='1']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;FLOOD
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ FLOOD
</xsl:otherwise>
</xsl:choose>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='9b']/Column[@ColumnOrder='2']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;HURRICANE
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ HURRICANE
</xsl:otherwise>
</xsl:choose>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='9b']/Column[@ColumnOrder='3']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;TORNADO
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ TORNADO
</xsl:otherwise>
</xsl:choose>
</td>
<td colspan="6" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;border-top:none;'>
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='1']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;COUNTY WELFARE DEPT.
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ COUNTY WELFARE DEPT.
</xsl:otherwise>
</xsl:choose>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='2']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;AMERICAN RED CROSS
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ AMERICAN RED CROSS
</xsl:otherwise>
</xsl:choose>
</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="3"  style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;border-top:none;'>
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='9b']/Column[@ColumnOrder='4']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;EARTHQUAKE
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ EARTHQUAKE
</xsl:otherwise>
</xsl:choose>
&#160;&#160;&#160;&#160;
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='9b']/Column[@ColumnOrder='5']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;OTHER(Specify)&#160;
<span style='color:blue;text-decoration:underline;font-weight:bold;'>
<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='9b']/Column[@ColumnOrder='6']/@TextValue"/>
    </span>
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ OTHER&#160;(Specify)_______________
</xsl:otherwise>
</xsl:choose>
</td>
<td colspan="6" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;border-top:none;'>
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='3']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;STATE WELFARE DEPT.
</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ STATE WELFARE DEPT.
</xsl:otherwise>
</xsl:choose>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='4']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;OTHER(Specify)&#160; 
    <span style='color:blue;text-decoration:underline;font-weight:bold;'>
<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='10']/Column[@ColumnOrder='5']/@TextValue"/>
    </span>

</xsl:when>
<xsl:otherwise>
&#160;&#160;&#160;&#160;__ OTHER&#160; (Specify)_______________
</xsl:otherwise>
</xsl:choose>

</td>
</tr>
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="3"  style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
11. PERIOD OF ISSUANCE TO DISASTER RELIEF RECIPIENTS
</td>
<td colspan="6" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
12. AMOUNT OF BENEFIT ALLOTMENT ISSUED TO EACH HOUSEHOLD
</td>
</tr>
<tr style='mso-height-source:userset;height:30pt;'>
<td colspan="3" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;border-top:none;'>
&#160;&#160;&#160;&#160;
FROM
<span style='text-decoration:underline;font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='1']/@TextValue"/>
    &#160;
    </span>&#160;
THROUGH    
<span style='text-decoration:underline;font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='11']/Column[@ColumnOrder='2']/@TextValue"/>
    &#160;
    </span>
<!--FROM______________ THROUGH_________________ -->
<br/>
&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style="font-size:7.5">(MM, DD, YYYY)</span>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style="font-size:7.5">(MM, DD, YYYY)</span>
</td>
<td colspan="6" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;border-top:none;'>
<xsl:choose>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value = 1">
&#160;&#160;&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;1/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 1/2 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 3/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ MONTH
</xsl:when>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value = 2">
&#160;&#160;&#160;&#160;&#160;&#160;
__ 1/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;1/2 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 3/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ MONTH
</xsl:when>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value = 3">
&#160;&#160;&#160;&#160;&#160;&#160;
__ 1/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 1/2 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160; 3/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ MONTH
</xsl:when>
<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='12']/Column[@ColumnOrder='1']/@Value = 4">
&#160;&#160;&#160;&#160;&#160;&#160;
__ 1/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 1/2 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 3/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
<span style='text-decoration:underline;font-weight:bold;'>
    &#160;X&#160;
    </span>&#160;MONTH
</xsl:when>
<xsl:otherwise>
__ &#160;1/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 1/2 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ 3/4 MONTH
&#160;&#160;&#160;&#160;&#160;&#160;
__ MONTH
</xsl:otherwise>
</xsl:choose>
<br/>&#160;
</td>
</tr>


<xsl:call-template name="columnHeader13" />

<xsl:choose>
	<xsl:when test="$programId = 'FD' or $programId='FD-D'">
		<xsl:call-template name="printRow13_5" />
	</xsl:when>
	<xsl:when test="$programId='FSP.292'">
		<xsl:call-template name="printRow13_13" />
	</xsl:when>
	<xsl:otherwise>
	<xsl:call-template name="printRow13_13" />
	</xsl:otherwise>
</xsl:choose>

</table>
</body>
</html>
</xsl:template>



<xsl:template name="ExcelPageBreaks">
	<xsl:param name="currPageNumber" />

	<xsl:if test="$currPageNumber = 1">
		<xsl:text disable-output-escaping="yes">
		&lt;x:PageBreaks>
		    &lt;x:RowBreaks>
		</xsl:text>
	</xsl:if>
	<xsl:text disable-output-escaping="yes">
	    &lt;x:RowBreak>
	    &lt;x:Row>
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$currPageNumber = 1">
		<xsl:value-of select="$HeaderRowsPage1 + $FooterRows + $Page1RowsFor13" />
	</xsl:when>	
	<xsl:otherwise>
		<xsl:value-of select="($HeaderRowsPage2 + $FooterRows + $Page2RowsFor13) * ($currPageNumber - 1) + $HeaderRowsPage1 + $FooterRows + $Page1RowsFor13" />
	</xsl:otherwise>
	</xsl:choose>
	<xsl:text disable-output-escaping="yes">
	    &lt;/x:Row>
	    &lt;/x:RowBreak>
	</xsl:text>
	<xsl:if test="$currPageNumber = $totalPage - 1 ">
		<xsl:text disable-output-escaping="yes">
	    &lt;/x:RowBreaks>
	&lt;/x:PageBreaks>
	</xsl:text>
	</xsl:if>
	<xsl:if test="$currPageNumber &lt; $totalPage - 1">
		<xsl:call-template name="ExcelPageBreaks">
			<xsl:with-param name="currPageNumber" select="$currPageNumber + 1" />
		</xsl:call-template>
	</xsl:if>
</xsl:template>

<!--FOOTER-TEMPLATE starts here-->
<xsl:template name="printformFoot">
  <xsl:param name="currPageNumber"/>

<!--
<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="11"  style='TEXT-ALIGN:center;vertical-align:bottom;font-size:9pt;
border-top:none;border-left:none;border-right:none;padding-top:0pt'>
I certify that this report is correct and complete to the best of my knowledge.
</td>
</tr>

<tr style='mso-height-source:userset;height:35pt;'>
<td colspan="11"  style='TEXT-ALIGN:LEFT;vertical-align:TOP;
border-top:none;border-left:none;border-right:none;padding-top:0pt'>
11. REMARKS<br/>&#160;&#160;&#160;&#160;&#160;      
<xsl:choose>
		<xsl:when test="contains(normalize-space(/Submissions/Submission/Remarks), '~')">
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') != '' and substring-after(normalize-space(/Submissions/Submission/Remarks), '~')!= ''">
				<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
				<br/>&#160;&#160;&#160;&#160;&#160;      
				<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') = ''">
			<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>	
			<xsl:if test="substring-after(normalize-space(/Submissions/Submission/Remarks),'~') = ''">
			<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="normalize-space(/Submissions/Submission/Remarks) = '~'">
			</xsl:if>
		</xsl:when>
		<xsl:otherwise>
		<xsl:value-of select = "normalize-space(/Submissions/Submission/Remarks)"/>
		</xsl:otherwise>
	</xsl:choose></td>
</tr>
-->

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="3"  style='TEXT-ALIGN:left;vertical-align:top;font-size:25pt
border-left:none;padding-top:0pt;'>
15. SIGNATURE
</td>
<td colspan="5"  style='TEXT-ALIGN:left;vertical-align:top;font-size:25pt
border-left:none;padding-top:0pt;'>
TITLE
</td>
<td colspan="1"  style='TEXT-ALIGN:left;vertical-align:top;font-size:25pt
border-left:none;padding-top:0pt;'>
DATE SIGNED<br/>
&#160;&#160;&#160;&#160;&#160;      <span style='font-weight:bold;mso-number-format:"mm\/dd\/yy";'>
<!--
<xsl:value-of select="/Submissions/Submission/SignDate"/>
-->

</span>
</td>
</tr>

<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="3" style='font-size:9.0pt;border-bottom:2.0pt solid'> 
		STAMP/CERTIFY DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>
	</td>
	<td colspan="5" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none;font-size:8.0pt'> 
		LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	</span>
	</td>
	<td colspan="1" style='font-size:9.0pt;border-bottom:2.0pt solid;'> 
		LAST UPDATED ON
		<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
	</td>
</tr>

<tr style='mso-height-source:userset;height:30pt;'>
<td colspan="2"  style='border-bottom:none;padding-top:0pt;text-align:left;vertical-align:top;font-size:7pt;border-right:none;
border-left:none;border-top:1.5pt solid;'>
FORM FNS-292 (02-92) <br/>Previous editions obsolete<br/>NDB Electronic Version
</td>
<td colspan="5"  style='border-bottom:none;padding-top:0pt;text-align:LEFT;vertical-align:top;font-size:7pt;border-right:none;
border-left:none;border-top:none;border-top:1.5pt solid;'>
This report is required by Regulations (7 CFR 250 and 7 CFR 274). <br/>The result of the emergency relief operations need to be comprehensive, accurate, and timely.
</td>
<td colspan="2"  style='padding-top:0pt;text-align:right;
border-left:none;border-right:none;border-top:1.5pt solid;font-size:6pt;border-bottom:none;'>

Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 

<br/>Page <xsl:value-of select="$currPageNumber"/> of <xsl:value-of select="$totalPage"/>

</td>
</tr>
</xsl:template>

<xsl:template name="footer">
	<xsl:param name="currPageNumber"/>
<tr style='mso-height-source:userset;height:50pt;'>
<td colspan="9" style='vertical-align:top;text-align:left;font-size:9pt;border-bottom:none;'>
14. REMARKS <span style='font-style:italic;'>(if more space is needed, attach sheet)</span>
<br/>
<xsl:choose>
		<xsl:when test="contains(normalize-space(/Submissions/Submission/Remarks), '~')">
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') != '' and substring-after(normalize-space(/Submissions/Submission/Remarks), '~')!= ''">
				<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
				<br/>&#160;&#160;&#160;&#160;&#160;      
				<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') = ''">
			<xsl:value-of select = "substring-after(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>	
			<xsl:if test="substring-after(normalize-space(/Submissions/Submission/Remarks),'~') = ''">
			<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
			</xsl:if>
			<xsl:if test="normalize-space(/Submissions/Submission/Remarks) = '~'">
			</xsl:if>
		</xsl:when>
		<xsl:otherwise>
		<xsl:value-of select = "normalize-space(/Submissions/Submission/Remarks)"/>
		</xsl:otherwise>
	</xsl:choose>

</td>
</tr>

<xsl:call-template name="printformFoot">
    <xsl:with-param name="currPageNumber" select="$currPageNumber"/>
</xsl:call-template>

</xsl:template>


<xsl:template name="header">
  <tr style='mso-height-source:userset;height:15pt;'>
<td colspan="9" style='PADDING-BOTTOM:0;font-weight:bold;border-bottom:2.0pt solid;padding-right:0;font-weight:bold;font-size:6pt;vertical-align:justify;text-align:right;border-top:none;
border-left:none;border-right:none;'>
FORM APPROVED OMB. NO. 0584-0037
</td>
</tr>

<tr style='mso-height-source:userset;height:15pt;'>
<td colspan="9"  style='text-align:center;font-size:10.0pt;border-bottom:none;'>
U.S DEPARTMENT OF AGRICULTURE. FOOD AND NUTRITION SERVICE
</td>
</tr>
<tr style='mso-height-source:userset;height:16pt;'>
<td colspan="9"  style='text-align:center;font-size:12.0pt;font-weight:bold;border-top:none;border-bottom:none;'>
REPORT OF FOOD STAMP BENEFIT ISSUANCE AND COMMODITY DISTRIBUTION FOR DISASTER RELIEF
</td>
</tr>
<tr style='mso-height-source:userset;height:47pt;'>
<td colspan="9" style='text-align:left;font-size:8.1pt;border-top:none;padding-right:0;'>
Public reporting burden for this collection of information is estimated to average .42 hours per response.
Including the time for reviewing instructions, searching existing data sources, gathering and maintaining
the data needed, and completing and reviewing the collection of information. Send comments regarding this burden
estimate or any other aspect of this collection of information, including suggestions for reducing this burden, to Dept.
of Agriculture, Clearance Office, OIRM, Rm. 404-W, Washington, D.C. 20250; and to the Office of Information and Regulatory
Affairs, Office of Management and Budget, Washington, D.C. 20503
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="9" style='height:25pt;font-size:9.5pt;border-bottom:none;'>
This report should be prepared as soon as possible after emergency relief operations are completed.  Send original to:  Regional Administrator, 
Food and Nutrition Service, USDA.
</td>
</tr>

<tr style='mso-height-source:userset;height:17pt;'>
<td colspan="9"  style='vertical-align:middle;text-align:left;font-size:10pt;font-weight:bold;border-top:none;border-bottom:none;'>
TYPE OF ASSISTANCE PROVIDED ("X" one and Complete Items Indicated.)
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="9"  style='vertical-align:middle;text-align:left;border-top:none;border-bottom:none;'>
&#160;&#160;&#160;&#160; 
<xsl:if test="/Submissions/Program/@ProgramId = 'FSP.292'">
<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
<b>&#160;&#160;FOOD COUPON ISSUANCE. Complete items 1, 2, 3, 4, 6, and 9 through 15.</b> If the authentication to issue food stamp benefits under disaster procedures is extended, 
a separate report should be submitted for each authorization period.
</xsl:if>
<xsl:if test="/Submissions/Program/@ProgramId = 'FD' or /Submissions/Program/@ProgramId = 'FD-D'">
<b>___&#160;&#160;FOOD COUPON BENEFIT ISSUANCE. Complete items 1, 2, 3, 4, 6, and 9 through 15.</b> If the authentication to issue food stamp benefits under disaster procedures is extended, 
a separate report should be submitted for each authorization period.
</xsl:if>
</td>
</tr>
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="9"  style='vertical-align:middle;text-align:left;border-top:none;border-bottom:none;'>
 &#160;&#160;&#160;&#160;
<xsl:if test="/Submissions/Program/@ProgramId = 'FD' or /Submissions/Program/@ProgramId = 'FD-D'">
<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span>
<b>&#160;&#160;COMMODITY DISTRIBUTION. Complete items 1 through 11, 14, and 15.</b> Amounts of commodities distributed for disaster relief should be reported
on Form FNS-155, under item 5J. "Disaster".
</xsl:if>
<xsl:if test="/Submissions/Program/@ProgramId = 'FSP.292'">
 <b>___ &#160;&#160;COMMODITY DISTRIBUTION. Complete items 1 through 11, 14, and 15.</b> Amounts of commodities distributed for disaster relief should be reported
on Form FNS-155, under item 5J. "Disaster".
</xsl:if>
</td>
</tr>


<tr style='mso-height-source:userset;height:14pt;'>
<td colspan="1"  style='vertical-align:top;text-align:left;font-size:9pt;border-bottom:none;'>
1. STATE NAME
</td>
<td colspan="2"  style='vertical-align:top;text-align:left;font-size:9pt;border-bottom:none;'>
2. AGENCY NAME
</td>
<td colspan="4"  style='vertical-align:top;text-align:left;font-size:9pt;border-bottom:none;'>
3. AGENCY CODE (7 Digits)
</td>
<td colspan="2"  style='vertical-align:top;text-align:left;font-size:9pt;border-bottom:none;'>
4. DISASTER DATE
</td>
</tr>
<tr style='mso-height-source:userset;height:12pt;'>
<td colspan="1"  style='vertical-align:top;text-align:left;font-size:8pt;border-top:none;border-bottom:none;'>

<span style='font-weight:bold'>&#160;&#160;&#160;&#160;&#160;&#160;
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
</span>
</td>
<td colspan="2"  style='vertical-align:top;text-align:left;font-size:9pt;border-top:none;border-bottom:none;'>
<span style='font-weight:bold'>
&#160;&#160;&#160;&#160; 
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>

</span>
</td>
<td colspan="4"  style='vertical-align:top;text-align:left;font-size:9pt;border-top:none;border-bottom:none;'>
<span style='font-weight:bold'>&#160;&#160;&#160;&#160;&#160;&#160;
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>   
</span>
</td>
<td colspan="2"  style='vertical-align:middle;text-align:left;font-size:9pt;border-top:none;border-bottom:none;'>

<span style='font-weight:bold;color:blue'>
&#160;
<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1' and @RowNumber='1']/Column[@ColumnOrder='1']/@TextValue"/>
</span> 
</td>
</tr>

</xsl:template>

<xsl:template name="printRow13_5">

<xsl:call-template name="printEmptyRow13">
	<xsl:with-param name="totalEmptyLength13" select="$Page1RowsFor13"/>
</xsl:call-template>
<xsl:call-template name="columnFooter13" />
<xsl:call-template name="footer">
	<xsl:with-param name="currPageNumber" select="1"/>
</xsl:call-template>


<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5' and @SortOrder > $Page1RowsFor5 ]">
	<xsl:sort select="@SortOrder + 10000"/>
	<xsl:variable name="currPageNumber">
		<xsl:value-of select="ceiling(position() div $Page2RowsFor5) + 1" />
	</xsl:variable>

	<xsl:if test="position() mod $Page2RowsFor5 = 1">
		<xsl:call-template name="header" />
		<xsl:call-template name="columnHeader5Page2" />
	</xsl:if>
	
	<tr style='mso-height-source:userset;height:20pt;'>
		<td colspan="5"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
			<span style='font-weight:bold;color:blue;'><xsl:value-of select="@LookupId"/></span>
		</td>
		<td colspan="4" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
			<span style='font-weight:bold;color:blue;'><xsl:value-of select="Column/@Value"/></span>
		</td>
	</tr>
	
	<xsl:if test="(position() mod $Page2RowsFor5 = 0) and (position() != $totalRow5 - $Page1RowsFor5)">
		<xsl:call-template name="columnFooter5" />
		
		<xsl:call-template name="footer">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>
	</xsl:if>
	
	<xsl:if test="(position() mod $Page2RowsFor5 = 0) and (position() = $totalRow5 - $Page1RowsFor5)">
		<xsl:call-template name="columnFooter5LastPage" />
		
		<xsl:call-template name="footer">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>
	</xsl:if>
	
	
	<xsl:if test="(position()  = $totalRow5 - $Page1RowsFor5) and (position() mod $Page2RowsFor5 != 0)">
	
		<xsl:if test="$totalEmptyRow5 &gt; 0">
			<xsl:call-template name="printEmptyRow5LastPage">
				<xsl:with-param name="totalEmptyLength5" select="$totalEmptyRow5"/>
			</xsl:call-template>
		</xsl:if>
		<xsl:call-template name="columnFooter5LastPage" />
		<xsl:call-template name="footer">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>
	</xsl:if>
	
</xsl:for-each>			
			
</xsl:template>

<xsl:template name="printRow13_13">
<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber='13']">
	<xsl:sort select="@RowIdentifier + 10000"/>
	<xsl:variable name="currPageNumber">
		<xsl:choose>
		<xsl:when test="position() &gt; $Page1RowsFor13">
			<xsl:value-of select="ceiling((position() - $Page1RowsFor13) div $Page2RowsFor13) + 1" />
		</xsl:when>	
		<xsl:otherwise>
			<xsl:value-of select="1" />
		</xsl:otherwise>
		</xsl:choose>
	</xsl:variable>

	<xsl:if test="(position() - $Page1RowsFor13) mod $Page2RowsFor13 = 1">
		<xsl:call-template name="header" />
		<xsl:call-template name="columnHeader13Page2" />
	</xsl:if>
	
	<tr style='mso-height-source:userset;height:20pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
			<span style='font-weight:bold;color:blue;'><xsl:value-of select="@LookupId"/></span>
		</td>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			<span style='font-weight:bold;color:blue;'><xsl:value-of select="Column[@ColumnOrder = 1]/@Value"/></span>
		</td>
		<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			<span style='font-weight:bold;color:blue;'><xsl:value-of select="Column[@ColumnOrder = 2]/@Value"/></span>
		</td>
		<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			<span style='font-weight:bold;color:blue;'><xsl:value-of select="Column[@ColumnOrder = 3]/@Value"/></span>
		</td>
		<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			<span style='font-weight:bold;color:blue;'><xsl:value-of select="Column[@ColumnOrder = 4]/@Value"/></span>
		</td>
	</tr>
	
	<xsl:if test="(position() = $Page1RowsFor13) and (position() != $totalRow13)">
		<xsl:call-template name="columnFooter13" />
		<xsl:call-template name="footer">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>
	</xsl:if>
	
	<xsl:if test="(position() - $Page1RowsFor13) mod $Page2RowsFor13 = 0 and position() &gt; $Page1RowsFor13 and position() &lt; $totalRow13 ">
		<xsl:call-template name="columnFooter13" />
		<xsl:call-template name="footer">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>
	</xsl:if>
	<xsl:if test="(position()  = $totalRow13) and ((position() - $Page1RowsFor13) mod $Page2RowsFor13 != 0) and (position() &gt; $Page1RowsFor13)">
	
		<xsl:if test="$totalEmptyRow13 &gt; 0">
			<xsl:call-template name="printEmptyRow13">
				<xsl:with-param name="totalEmptyLength13" select="$totalEmptyRow13"/>
			</xsl:call-template>
		</xsl:if>
		
		<xsl:call-template name="columnFooter13LastPage" />
		<xsl:call-template name="footer">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>
  
	</xsl:if>
	
	<xsl:if test="(position() = $totalRow13) and (position() &lt; $Page1RowsFor13)">
	
		<xsl:if test="$totalEmptyRow13 &gt; 0">
			<xsl:call-template name="printEmptyRow13">
				<xsl:with-param name="totalEmptyLength13" select="$totalEmptyRow13"/>
			</xsl:call-template>
		</xsl:if>
  
		
		<xsl:call-template name="columnFooter13LastPage" />
		<xsl:call-template name="footer">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>	
		
	</xsl:if>
	
	<xsl:if test="(position()  = $totalRow13) and ((position() - $Page1RowsFor13) mod $Page2RowsFor13 = 0)">
			<xsl:call-template name="columnFooter13LastPage" />
			<xsl:call-template name="footer">
				<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
			</xsl:call-template>	
	</xsl:if>
			
</xsl:for-each>

<xsl:if test="$totalRow13 =0">
	
	<xsl:call-template name="printEmptyRow13">
		<xsl:with-param name="totalEmptyLength13" select="$Page1RowsFor13"/>
	</xsl:call-template>
				
	<xsl:call-template name="columnFooter13LastPage" />
	<xsl:call-template name="footer">
		<xsl:with-param name="currPageNumber" select="1"/>
	</xsl:call-template>	
		
</xsl:if>	
			
</xsl:template>



<xsl:template name="columnFooter13">
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="3" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
TOTAL
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
<span style='font-weight:bold;color:blue;'></span>

</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="9" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
* Only list persons previously certified for the ongoing Food Stamp Program who received assistance under this disaster authorization.
</td>
</tr>

</xsl:template>


<xsl:template name="columnFooter5FirstPage">
<xsl:choose>
	<xsl:when test="$totalRow5 &gt; $Page1RowsFor5">
		<tr style='mso-height-source:userset;height:20pt;'>
			<td colspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:9pt;border-bottom:none;'>
			TOTAL
			</td>
			<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			<span style='font-weight:bold;'></span>
			</td>
		</tr>
	</xsl:when>	
	<xsl:otherwise>
		<tr style='mso-height-source:userset;height:20pt;'>
			<td colspan="2" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:9pt;border-bottom:none;'>
			TOTAL
			</td>
			<td colspan="1" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
			<xsl:if test="$programId = 'FD' or $programId='FD-D'">
				<span style='font-weight:bold;'><xsl:value-of select="$totalNumberPerson5"/></span>
			</xsl:if>
			</td>
		</tr>
	</xsl:otherwise>
</xsl:choose>
</xsl:template>


<xsl:template name="columnFooter5">
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="5" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:9pt;border-bottom:none;'>
TOTAL
</td>
<td colspan="4" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
<span style='font-weight:bold;'></span>
</td>
</tr>
</xsl:template>


<xsl:template name="columnFooter13LastPage">
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="3" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
TOTAL
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
   <xsl:choose>
    <xsl:when test="string-length($programId)>0">
      <xsl:value-of select="$totalHousehold"/>
    </xsl:when>   
    <xsl:otherwise>
    </xsl:otherwise> 
   </xsl:choose>
	
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
 <xsl:choose>
    <xsl:when test="string-length($programId)>0">
      <xsl:value-of select="$totalPerson"/>
    </xsl:when>   
    <xsl:otherwise>
    </xsl:otherwise> 
   </xsl:choose>
	
</td>
<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
   <xsl:choose>
    <xsl:when test="string-length($programId)>0">
     <xsl:value-of select="$totalCertifiedPerson"/>
    </xsl:when>   
    <xsl:otherwise>
    </xsl:otherwise> 
   </xsl:choose>
	
</td>
<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;border-top:1.5pt;'>
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='13T']/Column[@ColumnOrder = 4]/@Value &gt; 0">			
			<span><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='13T']/Column[@ColumnOrder = 4]/@Value,'$#,##0','number')"/></span>
		</xsl:when>
		<xsl:otherwise>
			<xsl:choose>
           <xsl:when test="string-length($programId)>0">
             $ 0
           </xsl:when>   
          <xsl:otherwise>
           </xsl:otherwise> 
          </xsl:choose>
		</xsl:otherwise>
	</xsl:choose>
</td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="9" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
* Only list persons previously certified for the ongoing Food Stamp Program who received assistance under this disaster authorization.
</td>
</tr>

</xsl:template>


<xsl:template name="columnFooter5LastPage">
<tr style='mso-height-source:userset;height:20pt;'>
<td colspan="5" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:9pt;border-bottom:none;'>
TOTAL
</td>
<td colspan="4" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
<span style='font-weight:bold;'><xsl:value-of select="$totalNumberPerson5"/></span>
</td>
</tr>
</xsl:template>

<xsl:template name="columnHeader13">

<tr style='mso-height-source:userset;height:17pt;'>
<td colspan="9" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
13. GIVE BREAKDOWN OF FOOD STAMP BENEFIT ISSUANCE FOR EACH PROJECT AREA AFFECTED
</td>
</tr>
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="3" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
NAME OF PROJECT AREA
</td>
<td colspan="2" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
NUMBER OF HOUSEHOLDS
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
TOTAL NUMBER OF PERSONS ASSISTED
</td>
<td colspan="2" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
*NUMBER OF CERTIFIED PERSONS
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
VALUE OF BENEFITS ISSUED
</td>
</tr>

</xsl:template>

<xsl:template name="columnHeader13Page2">

<tr style='mso-height-source:userset;height:17pt;'>
<td colspan="9" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
13. GIVE BREAKDOWN OF FOOD STAMP BENEFIT ISSUANCE FOR EACH PROJECT AREA AFFECTED (Cont'd)
</td>
</tr>
<tr style='mso-height-source:userset;height:25pt;'>
<td colspan="3" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
NAME OF PROJECT AREA
</td>
<td colspan="2" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
NUMBER OF HOUSEHOLDS
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
TOTAL NUMBER OF PERSONS ASSISTED
</td>
<td colspan="2" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
*NUMBER OF CERTIFIED PERSONS
</td>
<td colspan="1" style='vertical-align:middle;text-align:center;font-size:9pt;border-bottom:none;'>
VALUE OF BENEFITS ISSUED
</td>
</tr>

</xsl:template>


<xsl:template name="columnHeader5Page2">

<tr style='mso-height-source:userset;height:23pt;'>
<td colspan="9"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
5. TOTAL NUMBER OF PERSONS RECEIVING COMMODITIES, BY COUNTY (Cont'd)
</td>
</tr>
<tr style='mso-height-source:userset;height:22pt;'>
<td colspan="5"  style='vertical-align:middle;text-align:center;font-weight:bold;font-size:8pt;border-bottom:none;'>
COUNTY
</td>
<td colspan="4" style='vertical-align:middle;text-align:center;font-weight:bold;font-size:8pt;border-bottom:none;'>
TOTAL NO. PERSONS
</td>
</tr>

</xsl:template>


<xsl:template name="printEmptyRow13">
	<xsl:param name="totalEmptyLength13" />
	<xsl:if test="$totalEmptyLength13 &gt; 0">
		<tr style='mso-height-source:userset;height:20pt;'>
			<td colspan="3" style='vertical-align:middle;text-align:left;font-size:9pt;border-bottom:none;'>
			</td>
			<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			</td>
			<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			</td>
			<td colspan="2" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			</td>
			<td colspan="1" style='vertical-align:middle;text-align:right;font-size:9pt;border-bottom:none;'>
			</td>
		</tr>
  
		<xsl:call-template name="printEmptyRow13">
			<xsl:with-param name="totalEmptyLength13" select="$totalEmptyLength13 - 1"/>
		</xsl:call-template>  
	</xsl:if>
</xsl:template>

<xsl:template name="printEmptyRow5">
	<xsl:param name="totalEmptyLength5" />
	<xsl:if test="$totalEmptyLength5 &gt; 0">
		
		<tr style='mso-height-source:userset;height:20pt;'>
			<td colspan="2"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
			</td>
			<td colspan="1" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
			</td>
		</tr>

		<xsl:call-template name="printEmptyRow5">
			<xsl:with-param name="totalEmptyLength5" select="$totalEmptyLength5 - 1"/>
		</xsl:call-template>  
	</xsl:if>
</xsl:template>

<xsl:template name="printEmptyRow5LastPage">
	<xsl:param name="totalEmptyLength5" />
	<xsl:if test="$totalEmptyLength5 &gt; 0">
		
		<tr style='mso-height-source:userset;height:20pt;'>
			<td colspan="5"  style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
			</td>
			<td colspan="4" style='vertical-align:middle;text-align:center;font-size:8pt;border-bottom:none;'>
			</td>
		</tr>
  
		<xsl:call-template name="printEmptyRow5LastPage">
			<xsl:with-param name="totalEmptyLength5" select="$totalEmptyLength5 - 1"/>
		</xsl:call-template>  
	</xsl:if>
</xsl:template>

</xsl:stylesheet>


