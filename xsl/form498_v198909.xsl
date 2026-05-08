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
	{margin:1in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:landscape;
	mso-horizontal-page-align:center;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:717.2pt}
tr
	{mso-height-source:userset;
	height:14.2pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:7pt;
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
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
        &lt;x:Scale>99&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
    &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>42&lt;/x:Row>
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
        &lt;x:Scale>99&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
    &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>42&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
 &lt;x:ExcelName>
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
<col style="mso-width-source:userset;width:81.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:48.4pt"/>
<col style="mso-width-source:userset;width:50.4pt"/>
<col style="mso-width-source:userset;width:53.0pt"/>


  <tr style='mso-height-source:userset;height:8pt;font-weight:bold;'> 
    <td colspan="14" style='font-size:5pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">FORM APPROVED OMB NO. 0584-0045</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="14" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:18.0pt;font-weight:bold;'> 
    <td colspan="14" style='font-size:11pt;text-align:center;border: 1.2pt solid;border-left:none;border-right:none;border-top:none;'>
    WIC MONTHLY FINANCIAL AND PROGRAM STATUS REPORT</td>
  </tr>
  
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='border-left:none;border-bottom:none;'>1. STATE AGENCY</td>
    <td colspan="3" style='border-bottom:none;'>2. LETTER OF CREDIT NO.</td>
    <td colspan="2" style='border-bottom:none;'>3. REPORT MONTH</td>
    <td colspan="3" style='border-bottom:none;'>4. FY</td>
    <td colspan="2" style='border-right:none;border-bottom:none;'>5. DATE SUBMITTED</td>
    <td colspan="3" style='border-right:none;border-bottom:none;'>&#160;&#160;LATEST REPORT MONTH AND REVISION</td>

  </tr>
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='border-left:none;border-top:none;font-weight:bold;'>    
    		&#160;&#160;&#160;&#160;
    		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
	</td>
    <td colspan="3" style='border-top:none;font-weight:bold;'>
    		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/>
	</td>
    <td colspan="2" style='border-top:none;font-weight:bold;'>
    &#160;&#160;&#160;&#160;
		<xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
		<xsl:if test="string-length(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter) > 0">
			<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/>
			&#160;<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/@Level"/>
			&#160;<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
		</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth) > 0">
			<xsl:value-of select="substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth,5,6)"/>/<xsl:value-of select="substring(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CalendarYear,1,4)"/>
		</xsl:if>
    </td>
    
    <td colspan="3" style='border-top:none;'>
		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
		&#160;&#160;&#160;&#160;FY <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
</span>, <span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></span>, Revision <span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
		</xsl:if>
    </td>
    <td colspan="2" style='border-right:none;border-top:none;font-weight:bold;'>
    &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/SignDate"/>
    </td>
    <td colspan="3" style='border-right:none;border-top:none;font-weight:bold;'>
         <xsl:if test="string-length(/Submissions/Submission/LatestReport/@CYMonth) > 0">
			&#160;&#160;<span style='font-weight:bold;'>
			<xsl:value-of select="substring(/Submissions/Submission/LatestReport/@CYMonth,5,6)"/>/<xsl:value-of select="substring(/Submissions/Submission/LatestReport/@CYMonth,1,4)"/></span>, 
			<span style='font-weight:bold;'>Initial Report</span>, Revision&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LatestReport/@Revision"/></span>
		</xsl:if>	
    </td>

  </tr>
  
<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='border-left:none;border-top:none;'></td>
    <td colspan="1" style='text-align:center'>OCTOBER</td>
    <td colspan="1" style='text-align:center;'>NOVEMBER</td>
    <td colspan="1" style='text-align:center;'>DECEMBER</td>
    <td colspan="1" style='text-align:center;'>JANUARY</td>
    <td colspan="1" style='text-align:center;'>FEBRUARY</td>
    <td colspan="1" style='text-align:center;'>MARCH</td>
    <td colspan="1" style='text-align:center;'>APRIL</td>
    <td colspan="1" style='text-align:center;'>MAY</td>
    <td colspan="1" style='text-align:center;'>JUNE</td>
    <td colspan="1" style='text-align:center;'>JULY</td>
    <td colspan="1" style='text-align:center;'>AUGUST</td>
    <td colspan="1" style='text-align:center;'>SEPTEMBER</td>
    <td colspan="1" style='text-align:center;border-right:none;'>YTD TOTAL</td>
  </tr>

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'6. FOOD OBLIGATION'"/>
        	<xsl:with-param name="Id" select="'6'"/>  
  </xsl:call-template>  

<tr style='mso-height-source:userset;height:12.2pt;'> 
	<td colspan='14' style='border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
</tr>



<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='border-left:none;border-top:none;border-right:none;'>7B. FOOD OUTLAYS</td>
    <td colspan="11" style='border-left:none;border-top:none;border-right:none;'></td>
    <td colspan="2" style='text-align:right;border-left:none;border-top:none;border-right:none;'>7A. MO: TOTAL</td>
</tr>


<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;OCTOBER'"/>
        	<xsl:with-param name="Id" select="'7B1'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;NOVEMBER'"/>
        	<xsl:with-param name="Id" select="'7B2'"/>
</xsl:call-template>
<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;DECEMBER'"/>
        	<xsl:with-param name="Id" select="'7B3'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;JANUARY'"/>
        	<xsl:with-param name="Id" select="'7B4'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;FEBRUARY'"/>
        	<xsl:with-param name="Id" select="'7B5'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;MARCH'"/>
        	<xsl:with-param name="Id" select="'7B6'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;APRIL'"/>
        	<xsl:with-param name="Id" select="'7B7'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;MAY'"/>
        	<xsl:with-param name="Id" select="'7B8'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;JUNE'"/>
        	<xsl:with-param name="Id" select="'7B9'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;JULY'"/>
        	<xsl:with-param name="Id" select="'7B10'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;AUGUST'"/>
        	<xsl:with-param name="Id" select="'7B11'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;SEPTEMBER'"/>
        	<xsl:with-param name="Id" select="'7B12'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;OCTOBER'"/>
        	<xsl:with-param name="Id" select="'7B13'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;NOVEMBER'"/>
        	<xsl:with-param name="Id" select="'7B14'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;DECEMBER'"/>
        	<xsl:with-param name="Id" select="'7B15'"/>
</xsl:call-template>
<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;JANUARY'"/>
        	<xsl:with-param name="Id" select="'7B16'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;FEBRUARY'"/>
        	<xsl:with-param name="Id" select="'7B17'"/>
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;MARCH'"/>
        	<xsl:with-param name="Id" select="'7B18'"/>
</xsl:call-template>


<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'7C. WIC COMMOD'"/>
        	<xsl:with-param name="Id" select="'7C'"/>  
</xsl:call-template>

<xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'7D. TOTAL'"/>
        	<xsl:with-param name="Id" select="'7D'"/>  
</xsl:call-template>

<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='border-left:none;border-top:none;'>7E. CLOSED OUT</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='1']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='1']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='2']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='2']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='3']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='3']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='4']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='4']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='5']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='5']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='6']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='6']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='7']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='7']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='8']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='8']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='9']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='9']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='10']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='10']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='11']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='11']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
	<td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='12']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7E']/Column[@ColumnOrder='12']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>

    <td colspan="1" style='border-right:none;'>
	</td>
  </tr>    

<tr style='mso-height-source:userset;height:12.2pt;font-weight:bold;'> 
    <td colspan="14" style='font-size:8pt;border-left:none;border-right:none;'> 
      <div align="center">RECEIPTS AND RECOVERIES</div>
    </td>
</tr>


<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'8A. REBATES'"/>
        	<xsl:with-param name="Id" select="'8A'"/>  
</xsl:call-template>

<xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'8B. VENDOR COLL'"/>
        	<xsl:with-param name="Id" select="'8B'"/>  
</xsl:call-template>

<xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'8C. TOTAL'"/>
        	<xsl:with-param name="Id" select="'8C'"/>  
</xsl:call-template>

<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="3" style='border-left:none;border-right:none;border-bottom:none;font-weight:bold'>ADMINISTRATION (CUMULATIVE)</td>
    <td colspan="2" style='border-left:none;border-bottom:none;font-weight:bold'></td>
    <td colspan="9" rowspan="5" style='border-right:none;border-bottom:none;'>
    Public reporting burden for this collection of information is estimated to vary from 1.5 to 2.5 hours per response, with an average of 2 hours per
    response including time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and completing 
    and reviewing the collection of information. Send comments regarding this burden estimate or any other aspect of this collection of information,
    including suggestions for reducing this burden, to Department of Agriculture, Clearance Officer, OIRM, Room 404-W, Washington, D.C. 20250; and to
    the Office of Management and Budget, Paperwork Reduction Project (OMB #0584-0045), Washington, D.C. 20503. 
    </td>
</tr>


<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:right'>9A. OUTLAYS</td>
	<td colspan="2" style='border-left:none;border-top:none;text-align:right;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9A' ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:right'>9B. UNLIQUIDATED OBLIGATIONS</td>
	<td colspan="2" style='border-left:none;border-top:none;text-align:right;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9B' ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;text-align:right'>9C. TOTAL</td>
	<td colspan="2" style='border-left:none;border-top:none;text-align:right;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9C' ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="3" style='border-left:none;border-right:none;border-bottom:none;border-top:none;text-align:right;'>9D. UNLIQUIDATED BALANCE OF ADVANCES</td>
	<td colspan="2" style='border-left:none;border-top:none;text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='9D' ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:8.0pt;'> 
    <td colspan="5" style='border-left:none;border-top:none;border-bottom:none;'></td>
    <td colspan="9" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
</tr>

<tr style='mso-height-source:userset;height:10.0pt;'> 
    <td colspan="3" style='border: 2pt solid;vertical-align:bottom;font-size:5pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-498 (9-89) Previous edition obsolete</td>
    <td colspan="11" style='border: 2pt solid;vertical-align:bottom;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    </td>
</tr>
<tr style='mso-height-source:userset;height:8pt;'> 
    <td colspan="3" style='vertical-align:top;font-size:5pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="11" style='vertical-align:top;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 2</td>
</tr>

  <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'> 
    <td colspan="14" style='border:none;'></td> 
  </tr>

<pagebreak/>


  <tr style='mso-height-source:userset;height:8pt;font-weight:bold;'> 
    <td colspan="14" style='font-size:5pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">FORM APPROVED OMB NO. 0584-0045</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="14" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:18.0pt;font-weight:bold;'> 
    <td colspan="14" style='font-size:11pt;text-align:center;border: 1.2pt solid;border-left:none;border-right:none;border-top:none;'> WIC MONTHLY FINANCIAL AND PROGRAM STATUS REPORT</td>
  </tr>

<tr style='mso-height-source:userset;height:12.2pt;font-weight:bold;'> 
    <td colspan="14" style='font-size:8pt;border-left:none;border-right:none;'> 
      <div align="center">PARTICIPATION</div>
    </td>
</tr>
  
<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="2" style='border-left:none;border-right:none;border-top:none;'></td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;border-top:none;'>OCTOBER</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;border-top:none;'>NOVEMBER</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;border-top:none;'>DECEMBER</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;border-top:none;'>JANUARY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;border-top:none;'>FEBRUARY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;border-top:none;'>MARCH</td>
</tr>

<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="2" style='border-left:none;border-right:none;'>10. FEDERAL</td>
    <td colspan="1" style='font-size:6pt;text-align:center;'>a. INITIAL</td>
	<td colspan="1" style='font-size:6pt;text-align:center;'>b. CLOSEOUT</td>
	<td colspan="1" style='font-size:6pt;text-align:center;'>a. INITIAL</td>
	<td colspan="1" style='font-size:6pt;text-align:center;'>b. CLOSEOUT</td>
    <td colspan="1" style='font-size:6pt;text-align:center;'>a. INITIAL</td>
	<td colspan="1" style='font-size:6pt;text-align:center;'>b. CLOSEOUT</td>
    <td colspan="1" style='font-size:6pt;text-align:center;'>a. INITIAL</td>
	<td colspan="1" style='font-size:6pt;text-align:center;'>b. CLOSEOUT</td>
    <td colspan="1" style='font-size:6pt;text-align:center;'>a. INITIAL</td>
	<td colspan="1" style='font-size:6pt;text-align:center;'>b. CLOSEOUT</td>
    <td colspan="1" style='font-size:6pt;text-align:center;'>a. INITIAL</td>
	<td colspan="1" style='font-size:6pt;text-align:center;border-right:none;'>b. CLOSEOUT</td>
</tr>

<xsl:call-template name="fillHalf">
        <xsl:with-param name="itemId" select="10"/>
        <xsl:with-param name="rowId" select="1"/>
        <xsl:with-param name="whichhalf" select="1"/>
</xsl:call-template>  


<tr>
	<td colspan="2" style='border-left:none;border-right:none;'></td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>APRIL</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>MAY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>JUNE</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>JULY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>AUGUST</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>SEPTEMBER</td>
</tr>

<xsl:call-template name="fillHalf">
        <xsl:with-param name="itemId" select="10"/>
        <xsl:with-param name="rowId" select="1"/>
        <xsl:with-param name="whichhalf" select="2"/>        
</xsl:call-template>  


<tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="2" style='border-left:none;border-right:none;'>11. STATE</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>OCTOBER</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>NOVEMBER</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>DECEMBER</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>JANUARY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>FEBRUARY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>MARCH</td>
</tr>

<xsl:call-template name="fillHalf">
        <xsl:with-param name="itemId" select="11"/>
        <xsl:with-param name="rowId" select="1"/>
        <xsl:with-param name="whichhalf" select="1"/>        
</xsl:call-template>  

<tr>
	<td colspan="2" style='border-left:none;border-right:none;'></td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>APRIL</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>MAY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>JUNE</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>JULY</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>AUGUST</td>
    <td colspan="2" style='text-align:center;border-left:none;border-right:none;'>SEPTEMBER</td>
</tr>

<xsl:call-template name="fillHalf">
        <xsl:with-param name="itemId" select="11"/>
        <xsl:with-param name="rowId" select="1"/>
        <xsl:with-param name="whichhalf" select="2"/>       
</xsl:call-template>  


<tr style='mso-height-source:userset;height:35pt;'> 
    <td colspan="14" style='border-left:none;border-bottom:none;border-right:none;'>12. REMARKS<br/>
    &#160;&#160;&#160;&#160;&#160;&#160; <xsl:value-of select="/Submissions/Submission//Remarks"/></td>
</tr>

<tr style='mso-height-source:userset;height:25pt;'> 
    <td colspan="3" style='border-left:none;'>13. PREPARED BY</td>
    <td colspan="3" style='border-left:none;'>14. PHONE NO.</td>
    <td colspan="4" style='border-left:none;'>15. APPROVED BY</td>
    <td colspan="4" style='border-left:none;border-right:none;'>16. DATE<br/>
    <span style='mso-number-format:"\@";font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/>
    </span>
    </td>
</tr>


  <tr style='mso-height-source:userset;height:25pt;'> 
    <td colspan="6" style='border-left:none;'>STAMP DATE<br/>
		<span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>    
   </td>
    <td colspan="4" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="4" style='border-right:none;'>LAST UPDATED ON
    	<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:10.0pt;'> 
    <td colspan="3" style='border: 2pt solid;vertical-align:bottom;font-size:5pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-498 (9-89) Previous edition obsolete</td>
    <td colspan="11" style='border: 2pt solid;vertical-align:bottom;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
	Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
	</td>
  </tr>
  <tr style='mso-height-source:userset;height:8pt;'> 
    <td colspan="3" style='vertical-align:top;font-size:5pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="11" style='vertical-align:top;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 2 of 2</td>
  </tr>


</table>

</body>
</html>
</xsl:template>


<xsl:template name="fillHalf">
	<xsl:param name="itemId"/>
	<xsl:param name="rowId"/>
	<xsl:param name="whichhalf"/>
	
	<xsl:if test="$rowId &lt;=5">
		<tr style='mso-height-source:userset;height:12.2pt;'> 
		<td colspan="2" style='border-left:none;border-right:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
		<xsl:choose>
			<xsl:when test="$rowId=1">
				WOMEN
			</xsl:when>
			<xsl:when test="$rowId=2">
				INFANTS 
			</xsl:when>
			<xsl:when test="$rowId=3">
				CHILDREN
			</xsl:when>
			<xsl:when test="$rowId=4">
				TOTAL
			</xsl:when>
			<xsl:when test="$rowId=5">
				MIGRANTS
			</xsl:when>
		</xsl:choose></td>
		<xsl:variable name="temp" select="concat($itemId,'_',$rowId)"/>
		<xsl:call-template name="fillOneCell">
			<xsl:with-param name="month" select="substring(/Submissions/Submission/OnCYMonth/@CYMonth,5,6)"/>
			<xsl:with-param name="ind" select="1"/>  
			<xsl:with-param name="whichhalf" select="$whichhalf"/>
			<xsl:with-param name="temp" select="$temp"/>
		</xsl:call-template>  
		</tr> 
		
		<xsl:call-template name="fillHalf">
			<xsl:with-param name="itemId" select="$itemId"/>
			<xsl:with-param name="rowId" select="$rowId+1"/> 
			<xsl:with-param name="whichhalf" select="$whichhalf"/>
		</xsl:call-template>  
	</xsl:if>

</xsl:template>


<xsl:template name="fillOneCell">
	<xsl:param name="month"/>
	<xsl:param name="ind"/>
	<xsl:param name="whichhalf"/>
	<xsl:param name="temp"/>
	
	<xsl:if test ="$ind &lt;=6" >
	
	    <td colspan="1" >
			<xsl:attribute name="style">
				<xsl:choose>
					<xsl:when test="substring($temp,4,4)=4">
						text-align:right;border-right:none;
					</xsl:when>
					<xsl:otherwise>
						text-align:right;border-right:none;font-weight:bold;color:blue;
					</xsl:otherwise>
				</xsl:choose>
			</xsl:attribute>
			
			
			<xsl:choose>
				<xsl:when test="$whichhalf=1">
					<xsl:if test=" (($month + 3) mod 12) = $ind ">
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$temp ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
					</xsl:if>
				</xsl:when>
				<xsl:otherwise>
					<xsl:if test=" ( $month - 3) = $ind">
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$temp ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
					</xsl:if>
				</xsl:otherwise>
			</xsl:choose>
		</td>
	    <td colspan="1" >
			<xsl:attribute name="style">
				<xsl:choose>
					<xsl:when test="substring($temp,4,4)=4">
						text-align:right;border-right:none;
					</xsl:when>
					<xsl:otherwise>
						text-align:right;border-right:none;font-weight:bold;color:blue;
					</xsl:otherwise>
				</xsl:choose>
			</xsl:attribute>
			<xsl:choose>
				<xsl:when test="$whichhalf=1">
					<xsl:if test=" (($month + 3) mod 12) = $ind ">
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$temp ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/> 
					</xsl:if>
				</xsl:when>
				<xsl:otherwise>
					<xsl:if test="  ( $month - 3) = $ind">
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$temp ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/> 
					</xsl:if>
				</xsl:otherwise>
			</xsl:choose>
		</td>
 		<xsl:call-template name="fillOneCell">
        	<xsl:with-param name="month" select="$month"/>
        	<xsl:with-param name="ind" select="$ind+1"/>  
        	<xsl:with-param name="whichhalf" select ="$whichhalf"/>
        	<xsl:with-param name="temp" select="$temp"/>
		</xsl:call-template>  
   </xsl:if>
</xsl:template>

<xsl:template name="printOneRow">
	<xsl:param name="subTitle"/>
	<xsl:param name="Id"/>
  
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>
		<xsl:value-of select="$subTitle"/>
    </td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='9']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='10']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='11']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='12']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;border-right:none;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/> 
	</td>
  </tr>
</xsl:template>

<xsl:template name="printBlackRow">
	<xsl:param name="subTitle"/>
	<xsl:param name="Id"/>
  
  <tr style='mso-height-source:userset;height:12.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>
		<xsl:value-of select="$subTitle"/>
    </td>
    <td colspan="1" style='text-align:right;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='7']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='8']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='9']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='10']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='11']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='12']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;border-right:none;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='13']/@Value,'#,##0','number')"/> 
	</td>
  </tr>
</xsl:template>




</xsl:stylesheet>