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
	{margin:1in .0in 1in .0in;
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
	width:719.3pt}
tr
	{mso-height-source:userset;
	height:11.2pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:6pt;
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
       &lt;x:Row>39&lt;/x:Row>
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
       &lt;x:Row>39&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
 &lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$1:$N$71&lt;/x:Formula>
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
<col style="mso-width-source:userset;width:90.1pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:47.3pt"/>
<col style="mso-width-source:userset;width:1.0pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:32.0pt"/>
<col style="mso-width-source:userset;width:16.3pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:16.7pt"/>
<col style="mso-width-source:userset;width:31.6pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:48.3pt"/>
<col style="mso-width-source:userset;width:49.6pt"/>


  <tr style='mso-height-source:userset;height:9.2pt;font-weight:bold;'> 
    <td colspan="17" style='font-size:5pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">FORM APPROVED OMB NO. 0584-0045</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.0pt;'> 
    <td colspan="17" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Consumer Service</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'> 
    <td colspan="17" style='font-size:10pt;text-align:center;border: 1.2pt solid;border-left:none;border-right:none;border-top:none;'> WIC MONTHLY FINANCIAL MANAGEMENT AND PARTICIPATION REPORT</td>
  </tr>
  

  <tr style='mso-height-source:userset;height:11pt;'> 

    <td colspan="2" style='border-left:none;border-bottom:none;'>STATE</td>
    <td colspan="4" style='border-bottom:none;'>LOC</td>
    <td colspan="4" style='border-bottom:none;'>FISCAL YEAR</td>
    <td colspan="4" style='border-bottom:none;'>REPORT MONTH/CALENDAR YEAR</td>
    <td colspan="3" style='border-right:none;border-bottom:none;'>DATE SUBMITTED</td>
  </tr>
  <tr style='mso-height-source:userset;height:11pt;'> 
    <td colspan="2" style='border-left:none;border-top:none;font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
	</td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LetterOfCredit/@LetterOfCreditNumber"/></td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;'>
		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
		FY&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></span>,&#160;Revision&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
		</xsl:if>
	</td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;font-weight:bold;'>		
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
    <td colspan="3" style='mso-number-format:"\@";border-right:none;border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/></td>
  </tr>
  
  
 <tr style='mso-height-source:userset;height:11pt;'> 
    <td colspan="2" style='border-left:none;border-bottom:none;'>SEVEN DIGIT CODE</td>
    <td colspan="4" style='border-bottom:none;'>DATA SIGNED</td>
    <td colspan="4" style='border-bottom:none;'>DATE RECEIVED IN R/O</td>
    <td colspan="4" style='border-bottom:none;'>LATEST REPORT MONTH AND REVISION</td>
    <td colspan="3" style='border-right:none;border-bottom:none;'>
     <span style='text-decoration:underline;font-weight:bold;'>
    <xsl:choose>
		<xsl:when test="(/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CYMonth = /Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth)">
			<xsl:text>&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise>
			<xsl:text>__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>    </span>
&#160;&#160;&#160;MONTHLY REPORT</td>
  </tr>
  <tr style='mso-height-source:userset;height:11pt;'> 
    <td colspan="2" style='mso-number-format:"\@";border-left:none;border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/></td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/></td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/StampDate"/></td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;'>
		<xsl:if test="string-length(/Submissions/Submission/LatestReport/@CYMonth) > 0">
			<span style='font-weight:bold'><xsl:value-of select="substring(/Submissions/Submission/LatestReport/@CYMonth,5,6)"/>/<xsl:value-of select="substring(/Submissions/Submission/LatestReport/@CYMonth,1,4)"/></span>,&#160;
			Revision&#160;<span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/LatestReport/@Revision"/></span>
		</xsl:if>	
	</td>
    <td colspan="3" style='border-right:none;border-top:none;'>
    <span style='text-decoration:underline;font-weight:bold;'>
    <xsl:choose>
		<xsl:when test="(/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@CYMonth > /Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CYMonth)">
		<xsl:text>&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise>
		<xsl:text>__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>
    </span>
    &#160;&#160;&#160;ANNUAL CLOSEOUT REPORT</td>
  </tr>



  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="17" style='border-bottom:none;border-left:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>Food Obligation Estimates</td>
    <td colspan="1" style='text-align:center;'>OCTOBER</td>
    <td colspan="2" style='text-align:center;'>NOVEMBER</td>
    <td colspan="1" style='text-align:center;'>DECEMBER</td>
    <td colspan="1" style='text-align:center;'>JANUARY</td>
    <td colspan="1" style='text-align:center;'>FEBRUARY</td>
    <td colspan="2" style='text-align:center;'>MARCH</td>
    <td colspan="1" style='text-align:center;'>APRIL</td>
    <td colspan="1" style='text-align:center;'>MAY</td>
    <td colspan="1" style='text-align:center;'>JUNE</td>
    <td colspan="2" style='text-align:center;'>JULY</td>
    <td colspan="1" style='text-align:center;'>AUGUST</td>
    <td colspan="1" style='text-align:center;'>SEPTEMBER</td>
    <td colspan="1" style='border-right:none;text-align:center;'>YTD TOTAL</td>
  </tr>
  
  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'1. Gross Obligation'"/>
        	<xsl:with-param name="Id" select="1"/>  
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'2. Estimated Rebate'"/>
        	<xsl:with-param name="Id" select="2"/>  
  </xsl:call-template>  
  
   <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'3. Net Federal Obligation'"/>
        	<xsl:with-param name="Id" select="3"/>  
  </xsl:call-template>  

  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="17" style='border-left:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>Food Outlays Actual</td>
    <td colspan="1" style='text-align:center;'>OCTOBER</td>
    <td colspan="2" style='text-align:center;'>NOVEMBER</td>
    <td colspan="1" style='text-align:center;'>DECEMBER</td>
    <td colspan="1" style='text-align:center;'>JANUARY</td>
    <td colspan="1" style='text-align:center;'>FEBRUARY</td>
    <td colspan="2" style='text-align:center;'>MARCH</td>
    <td colspan="1" style='text-align:center;'>APRIL</td>
    <td colspan="1" style='text-align:center;'>MAY</td>
    <td colspan="1" style='text-align:center;'>JUNE</td>
    <td colspan="2" style='text-align:center;'>JULY</td>
    <td colspan="1" style='text-align:center;'>AUGUST</td>
    <td colspan="1" style='text-align:center;'>SEPTEMBER</td>
    <td colspan="1" style='border-right:none;text-align:center;'>YTD TOTAL</td>
  </tr>
  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'4. Actual Outlays'"/>
        	<xsl:with-param name="Id" select="4"/>  
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'5. Rebates Billed'"/>
        	<xsl:with-param name="Id" select="5"/>  
  </xsl:call-template>  


  <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'6. Net Federal Outlays'"/>
        	<xsl:with-param name="Id" select="6"/>  
  </xsl:call-template>  

  
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>&#160;&#160;7. Month Closed Out (Y/N)</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='1']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>
	</td>
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='2']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
       	  </xsl:choose>	
    </td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='3']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		</xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='4']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='4']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='5']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='5']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='6']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='6']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='7']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='7']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='8']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='8']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='9']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='9']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='10']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='10']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='11']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='11']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		  <xsl:choose>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='12']/@Value = 1">
				<xsl:text>Y</xsl:text>
			</xsl:when>
			<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='7']/Column[@ColumnOrder='12']/@Value = 0">
				<xsl:text>N</xsl:text>
			</xsl:when>
		  </xsl:choose>	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;border-right:none;'>
	</td>
  </tr>


  <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'YTD Cost (Optional Use)'"/>
        	<xsl:with-param name="Id" select="'7e'"/>  
  </xsl:call-template>  



  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="17" style='border-left:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>Federal Participation</td>
    <td colspan="1" style='text-align:center;'>OCTOBER</td>
    <td colspan="2" style='text-align:center;'>NOVEMBER</td>
    <td colspan="1" style='text-align:center;'>DECEMBER</td>
    <td colspan="1" style='text-align:center;'>JANUARY</td>
    <td colspan="1" style='text-align:center;'>FEBRUARY</td>
    <td colspan="2" style='text-align:center;'>MARCH</td>
    <td colspan="1" style='text-align:center;'>APRIL</td>
    <td colspan="1" style='text-align:center;'>MAY</td>
    <td colspan="1" style='text-align:center;'>JUNE</td>
    <td colspan="2" style='text-align:center;'>JULY</td>
    <td colspan="1" style='text-align:center;'>AUGUST</td>
    <td colspan="1" style='text-align:center;'>SEPTEMBER</td>
    <td colspan="1" style='border-right:none;text-align:center;'>YTD TOTAL</td>
  </tr>
  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'8. a. Women Pregnant'"/>
        	<xsl:with-param name="Id" select="'8a'"/>  
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;b. Women Breastfeeding'"/>
        	<xsl:with-param name="Id" select="'8b'"/>  
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;c. Women Postpartum'"/>
        	<xsl:with-param name="Id" select="'8c'"/>  
  </xsl:call-template>  
  
  <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;d. Total Women'"/>
        	<xsl:with-param name="Id" select="'8d'"/>  
  </xsl:call-template>  

   
   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'9. Infants'"/>
        	<xsl:with-param name="Id" select="9"/>  
  </xsl:call-template>  

  
   <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'10. Children'"/>
        	<xsl:with-param name="Id" select="10"/>  
  </xsl:call-template>  
  
  <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'11. Total Fed Participation'"/>
        	<xsl:with-param name="Id" select="'11'"/>  
  </xsl:call-template>  


  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="17" style='border-left:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>State Part &amp; Exp (Optional)</td>
    <td colspan="1" style='text-align:center;'>OCTOBER</td>
    <td colspan="2" style='text-align:center;'>NOVEMBER</td>
    <td colspan="1" style='text-align:center;'>DECEMBER</td>
    <td colspan="1" style='text-align:center;'>JANUARY</td>
    <td colspan="1" style='text-align:center;'>FEBRUARY</td>
    <td colspan="2" style='text-align:center;'>MARCH</td>
    <td colspan="1" style='text-align:center;'>APRIL</td>
    <td colspan="1" style='text-align:center;'>MAY</td>
    <td colspan="1" style='text-align:center;'>JUNE</td>
    <td colspan="2" style='text-align:center;'>JULY</td>
    <td colspan="1" style='text-align:center;'>AUGUST</td>
    <td colspan="1" style='text-align:center;'>SEPTEMBER</td>
    <td colspan="1" style='border-right:none;text-align:center;'>YTD TOTAL</td>
  </tr>
   
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'12. a. Women'"/>
        	<xsl:with-param name="Id" select="'12a'"/>  
  </xsl:call-template>  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;b. Infants'"/>
        	<xsl:with-param name="Id" select="'12b'"/>  
  </xsl:call-template>  
  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;c. Children'"/>
        	<xsl:with-param name="Id" select="'12c'"/>  
  </xsl:call-template>  
  <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;&#160;d. Total State Part'"/>
        	<xsl:with-param name="Id" select="'12d'"/>  
  </xsl:call-template>  

  <xsl:call-template name="printOneRow">
        	<xsl:with-param name="subTitle" select="'13. State Food Outlays'"/>
        	<xsl:with-param name="Id" select="13"/>  
  </xsl:call-template>  


  <tr style='mso-height-source:userset;height:35.0pt;'> 
    <td colspan="17" style='border-left:none;border-right:none;'> 
    Public reporting burden for this collection of information is estimated to vary from 1.5 to 2.5 hours per response, with an average of 2 hours per
    response including time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and completing 
    and reviewing the collection of information. Send comments regarding this burden estimate or any other aspect of this collection of information,
    including suggestions for reducing this burden, to Department of Agriculture, Clearance Officer, OIRM, Room 404-W, Washington, D.C. 20250; and to
    the Office of Management and Budget, Paperwork Reduction Project (OMB #0584-0045), Washington, D.C. 20503. 
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:10.0pt;'> 
    <td colspan="14" style='border:2pt solid;vertical-align:bottom;font-size:5pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-498 (4-92) Previous edition obsolete</td>
    <td colspan="3" style='border: 2pt solid;vertical-align:bottom;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
	Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:8pt;'> 
    <td colspan="14" style='vertical-align:top;font-size:5pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="3" style='vertical-align:top;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 2</td>
  </tr>
  <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'> 
    <td colspan="17" style='border:none;'></td> 
  </tr>




  <tr style='mso-height-source:userset;height:9.2pt;font-weight:bold;'> 
    <td colspan="17" style='font-size:5pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">FORM APPROVED OMB NO. 0584-0045</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.0pt;'> 
    <td colspan="17" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20.0pt;font-weight:bold;'> 
    <td colspan="17" style='font-size:10pt;text-align:center;border: 1.2pt solid;border-left:none;border-right:none;border-top:none;'> WIC MONTHLY FINANCIAL MANAGEMENT AND PARTICIPATION REPORT</td>
  </tr>

 <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    14. FOOD FUNDS AVAILABLE FOR FY
    </td>
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
    <td colspan="7" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
  </tr>
 
 <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;a. Current Year Grant'"/>
        	<xsl:with-param name="Id" select="'14a'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;b. Spendforward From Prior Year'"/>
        	<xsl:with-param name="Id" select="'14b'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  

   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;c. Spendback From Current Year'"/>
        	<xsl:with-param name="Id" select="'14c'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;d. Estimated Conversion'"/>
        	<xsl:with-param name="Id" select="'14d'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  

   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;e. Other Adjustments'"/>
        	<xsl:with-param name="Id" select="'14e'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;f. Current Year Spendforward'"/>
        	<xsl:with-param name="Id" select="'14f'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;g. Spendback From Next Year'"/>
        	<xsl:with-param name="Id" select="'14g'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;h. Total'"/>
        	<xsl:with-param name="Id" select="'14h'"/> 
        	<xsl:with-param name="flag" select="0"/> 
  </xsl:call-template>  


 <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    15. ADMIN FUNDS AVAILABLE FOR FY
    </td>
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
    <td colspan="7" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
  </tr>
  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;a. Current Year Grant'"/>
        	<xsl:with-param name="Id" select="'15a'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;b. Spendforward From Prior Year'"/>
        	<xsl:with-param name="Id" select="'15b'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  

   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;c. Spendback From Current Year'"/>
        	<xsl:with-param name="Id" select="'15c'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;d. Estimated Conversion'"/>
        	<xsl:with-param name="Id" select="'15d'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  

   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;e. Other Adjustments'"/>
        	<xsl:with-param name="Id" select="'15e'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;f. Current Year Spendforward'"/>
        	<xsl:with-param name="Id" select="'15f'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;g. Spendback From Next Year'"/>
        	<xsl:with-param name="Id" select="'15g'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
   <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;h. Total'"/>
        	<xsl:with-param name="Id" select="'15h'"/> 
        	<xsl:with-param name="flag" select="0"/> 
  </xsl:call-template>  
  

   <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="17" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
  </tr>
  
  
   <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    16. YEAR TO DATE ADMIN COSTS:
    </td>
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
	</td>
    <td colspan="7" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
  </tr>
  
  
  <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;a. Outlays'"/>
        	<xsl:with-param name="Id" select="'16a'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
 
 <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;b. Unliquidated Obligations'"/>
        	<xsl:with-param name="Id" select="'16b'"/> 
        	<xsl:with-param name="flag" select="1"/> 
  </xsl:call-template>  
  
  <xsl:call-template name="printShortRow">
        	<xsl:with-param name="subTitle" select="'&#160;&#160;&#160;&#160;&#160;c. Total'"/>
        	<xsl:with-param name="Id" select="'16c'"/> 
        	<xsl:with-param name="flag" select="0"/> 
  </xsl:call-template>  
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="17" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
  </tr>  


  
  
  
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="17" style='border-left:none;border-right:none;border-bottom:none;'>Remarks:
    </td>
  </tr>  
  <tr style='mso-height-source:userset;height:35pt;'> 
    <td colspan="17" style='mso-number-format:"\@";border-top:none;border-left:none;border-right:none;border-top:none;font-weight:bold;'>
    &#160;&#160;&#160;&#160;<xsl:value-of select="Submission/Remarks"/></td>
  </tr>  
 <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="3" style='border-left:none;border-bottom:none;'>PREPARED BY</td>
    <td colspan="4" style='border-bottom:none;'>PHONE NO.</td>
    <td colspan="4" style='border-bottom:none;'>APPROVED BY</td>
    <td colspan="4" style='border-bottom:none;'>TITLE</td>
    <td colspan="2" style='border-right:none;border-bottom:none;'>DATE </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="3" style='border-left:none;border-top:none;'></td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;'><span style='font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/Agency/@PhoneNumber"/></span></td>
    <td colspan="4" style='border-top:none;text-align:right;'></td>
    <td colspan="4" style='border-top:none;text-align:right;'></td>
    <td colspan="2" style='mso-number-format:"\@";border-right:none;border-top:none;font-weight:bold;'>
    <xsl:value-of select="/Submissions/Submission/SignDate"/>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:22.3pt;'> 
    <td colspan="7" style='border-left:none;'>STAMP DATE<br/>
		<span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>    
   </td>
    <td colspan="4" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="6" style='border-right:none;'>LAST UPDATED ON
    	<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="14" style='border: 2pt solid;vertical-align:bottom;font-size:5pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-498 (4-92) Previous edition obsolete</td>
    <td colspan="3" style='border: 2pt solid;vertical-align:bottom;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
	Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
	</td>
  </tr>
  <tr style='mso-height-source:userset;height:8pt;'> 
    <td colspan="14" style='vertical-align:top;font-size:5pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="3" style='vertical-align:top;font-size:5pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 2 of 2</td>
  </tr>
  
</table>

</body>
</html>

</xsl:template>



<xsl:template name="printOneRow">
	<xsl:param name="subTitle"/>
	<xsl:param name="Id"/>
  
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>&#160;
		<xsl:value-of select="$subTitle"/>
    </td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='2']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='4']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='5']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='6']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='7']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='8']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='9']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='10']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='11']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;font-weight:bold;color:blue;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='12']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;border-right:none;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='13']/@Value,'#,##0','number')"/> 
	</td>
  </tr>

</xsl:template>

<xsl:template name="printBlackRow">
	<xsl:param name="subTitle"/>
	<xsl:param name="Id"/>
  
  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="1" style='border-left:none;border-right:none;'>&#160;
		<xsl:value-of select="$subTitle"/>
    </td>
    <td colspan="1" style='text-align:right;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='1']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="2" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='2']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='3']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='4']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='5']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="2" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='6']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='7']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='8']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='9']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="2" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='10']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='11']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='12']/@Value,'#,##0','number')"/> 
	</td>
    <td colspan="1" style='text-align:right;border-right:none;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='13']/@Value,'#,##0','number')"/> 
	</td>
  </tr>

</xsl:template>
  
  
  <xsl:template name="printShortRow">
	<xsl:param name="subTitle"/>
	<xsl:param name="Id"/>
	<xsl:param name="flag"/>
 <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
    <td colspan="3" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    <xsl:value-of select="$subTitle"/>
    </td>
    <xsl:choose>
		<xsl:when test="$flag=1">
		    <td colspan="3" style='border-left:none;border-right:none;border-top:none;text-align:right;font-weight:bold;color:blue;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='1']/@Value,'#,##0','number')"/> 
			</td>
		</xsl:when>
		<xsl:when test="$flag=0">
		    <td colspan="3" style='border-left:none;border-right:none;border-top:none;text-align:right;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id]/Column[ @ColumnOrder='1']/@Value,'#,##0','number')"/> 
			</td>
		</xsl:when>
    </xsl:choose>
            
    <td colspan="7" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
    </td>
  </tr>

</xsl:template>
</xsl:stylesheet>