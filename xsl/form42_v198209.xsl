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
<xsl:variable name = "AgencyId"><xsl:value-of select="substring(/Submissions/Submission/Agency/@AgencyId,3,3)"/></xsl:variable> 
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
	margin:.4in .0in .25in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:landscape;
	mso-horizontal-page-align:center;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:700.0pt}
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
<col style="mso-width-source:userset;width:132.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>
<col style="mso-width-source:userset;width:71.0pt"/>

<tr style='mso-height-source:userset;height:10.0pt;'> 
	<td colspan="9" style='font-size:7.0pt;font-weight:bold;border-top:none;border-left:none;border-right:none;border-bottom:2.0pt solid'> 
		<div align="right">FORM APPROVED OMB NO. 0584-0062</div>
	</td>
</tr>
<tr style='mso-height-source:userset;height:23.0pt;'> 
	<td colspan="5" style='border-bottom:none;border-left:none;text-align:center;font-weight:bold;'> 
		UNITED STATES DEPARTMENT OF AGRICULTURE<br/> 
		<span style='font-weight:normal;font-size:7.0pt'>
		FOOD AND NUTRITION SERVICE
		</span>
	</td>
	<td rowspan="3" colspan="2" style='font-size:7.5pt;border-bottom:none;'>AGENCY CODE
		<br/><br/>
		<span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
		<br/><xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
	</span>
	</td>
	<td colspan="2" style='font-size:7.5pt;border-right:none;'>FISCAL YEAR
	<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
		<br/>
		<span style='font-weight:bold;'>
		<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
		</span>, Revision
		<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Revision"/> 
		</span>
	</xsl:if>
	</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
	<td colspan="5" style='font-weight:bold;border-bottom:none;border-top:none;border-left:none;font-size:9.0pt;'> 
		<div align="center">ANNUAL REPORT FOR THE NUTRITION EDUCATION &amp; TRAINING PROGRAM</div>
	</td>
	<td rowspan="2" colspan="2" style='font-size:7.5pt;border-top:none;border-bottom:none;border-right:none;'> 
		PREPARED BY 
		<span style='font-style:italic;'>(Check one)</span><br/>
		<xsl:choose> 
			<xsl:when test="$AgencyId !='943'">
				<span style='font-weight:bold;'>
		   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
					<span style='text-decoration:underline;'>
					&#160;&#160;X&#160;&#160;</span>&#160;
				</xsl:if>
		   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) = 0">
					<span style='text-decoration:underline;'>
					&#160;&#160;&#160;&#160;&#160;&#160;</span>&#160;
				</xsl:if>
					STATE AGENCY<br/>
				</span>	
				<span style='font-weight:bold;'>
					___&#160;&#160;REGIONAL OFFICE</span>
			</xsl:when>
			<xsl:otherwise>
				<span style='font-weight:bold;'>___&#160;&#160;STATE AGENCY<br/>
		   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
					<span style='text-decoration:underline;'>
					&#160;&#160;X&#160;&#160;</span>
				</xsl:if>
		   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) = 0">
					<span style='text-decoration:underline;'>
					&#160;&#160;&#160;&#160;&#160;&#160;</span>&#160;
				</xsl:if>
		   			REGIONAL OFFICE
				</span>
			</xsl:otherwise>
		</xsl:choose>
	</td>
</tr>
<tr style='mso-height-source:userset;height:30.0pt;'> 
	<td  colspan="2" style='border-top:none;border-left:none;border-right:none;font-size:7.0pt;font-style:italic'> 
		State Agency: Report is due in Regional Office within 30 days<br/>
		after the close of the Fiscal Year. Send original and copy to<br/>Regional Administrator, Food and Nutrition Service.
	</td>
	<td  colspan="3" style='border-top:none;border-left:none;font-size:7.0pt;font-style:italic'> 
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Regional Office: Retain original; mail duplicate to the Director,<br/>
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Management Information Division within 30 days after the<br/>
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;close of the fiscal year.
	</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="9" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;font-weight:bold;font-size:9.0pt;'>PART I - CHILDREN</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt'> 
    <td rowspan="4" colspan="1" style='border-left:none;FONT-SIZE:7.0PT;'>A. NUMBER OF CHILDREN<br/>RECEIVING NUTRITION EDUCATION<br/>INSTRUCTION AND NUMBER OF<br/>SCHOOLS REACHED</td>
    <td rowspan="1" colspan="4" style='border-left:none;FONT-WEIGHT:BOLD;FONT-SIZE:8.0PT;text-align:center'>PUBLIC</td>
    <td rowspan="1" colspan="4" style='border-left:none;FONT-WEIGHT:BOLD;FONT-SIZE:8.0PT;text-align:center;border-right:none'>PRIVATE</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>SCHOOLS</td>
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>CHILD CARE INSTITUTIONS</td>
	<td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>SCHOOLS</td>
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;border-right:none;font-weight:bold;'>CHILD CARE INSTITUTIONS</td>
</tr>
<tr style='mso-height-source:userset;height:30.0pt;'> 
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>CHILDREN<br/>(1)</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>NO. OF<br/>SCHOOLS<br/>(2)</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>CHILDREN<br/>(3)</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>NO. OF<br/>INSTITUTIONS<br/>(4)</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>CHILDREN<br/>(5)</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>NO. OF<br/>SCHOOLS<br/>(6)</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>CHILDREN<br/>(7)</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;border-right:none;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>NO. OF<br/>INSTITUTIONS<br/>(8)</td>
</tr>
<tr style='mso-height-source:userset;height:23.0pt;'> 
	 <xsl:call-template name="PrintRow">
    <xsl:with-param name="currRowNumber" select="'1A'"/>
    </xsl:call-template> 
</tr>
<tr style='mso-height-source:userset;height:23.0pt;'> 
	<td style='border-left:none;FONT-SIZE:7.0PT;'> 
		B. ESTIMATED TARGET<br/>POPULATION
	</td>
	<xsl:call-template name="PrintRow">
    <xsl:with-param name="currRowNumber" select="'1B'"/>
    </xsl:call-template> 
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="9" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;font-weight:bold;font-size:9.0pt;'>PART II - EDUCATORS</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan="4" colspan="1" style='border-left:none;FONT-SIZE:7.0PT;'>A. NUMBER OF EDUCATORS<br/>RECEIVING TRAINING IN NUTRITION<br/>EDUCATION THROUGH<br/>ACCREDITED COLLEGE COURSES,<br/>CONTINUING EDUCATION<br/>WORKSHOPS AND SEMINARS AND<br/>TOTAL NUMBER OF HOURS OF<br/>INSTITUTION PROVIDED </td>
    <td rowspan="1" colspan="4" style='border-left:none;FONT-WEIGHT:BOLD;FONT-SIZE:8.0PT;text-align:center'>PUBLIC</td>
    <td rowspan="1" colspan="4" style='border-left:none;FONT-WEIGHT:BOLD;FONT-SIZE:8.0PT;text-align:center;border-right:none'>PRIVATE</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>SCHOOLS</td>
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>CHILD CARE INSTITUTIONS</td>
	<td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>SCHOOLS</td>
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;border-right:none;font-weight:bold;'>CHILD CARE INSTITUTIONS</td>
</tr>
<tr style='mso-height-source:userset;height:30.0pt;'> 
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;border-right:none;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
</tr>
<tr style='mso-height-source:userset;height:23.0pt;'> 
	 <xsl:call-template name="PrintRow">
    <xsl:with-param name="currRowNumber" select="'2A'"/>
    </xsl:call-template> 
 </tr>
<tr style='mso-height-source:userset;height:23.0pt;'> 
	<td style='border-left:none;font-size:7.0pt'> 
		B. ESTIMATED TARGET<br/>POPULATION
	</td>
	<xsl:call-template name="PrintRow">
    <xsl:with-param name="currRowNumber" select="'2B'"/>
    </xsl:call-template> 
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="9" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;font-weight:bold;font-size:9.0pt;'>PART III - FOODSERVICE PERSONNEL</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan="4" colspan="1" style='border-left:none;FONT-SIZE:7.0PT;'>A. NUMBER OF FOODSERVICE<br/>PERSONNEL RECEIVING NUTRITION<br/>OR FOODSERVICE MANAGEMENT<br/>TRAINING THROUGH ACCREDITED<br/>COLLEGE COURSES, CONTINUING<br/>EDUCATION WORKSHOPS AND<br/>SEMINARS AND TOTAL NUMBER OF<br/>HOURS OF INSTITUTION PROVIDED </td>
    <td rowspan="1" colspan="4" style='border-left:none;FONT-WEIGHT:BOLD;FONT-SIZE:8.0PT;text-align:center'>PUBLIC</td>
    <td rowspan="1" colspan="4" style='border-left:none;FONT-WEIGHT:BOLD;FONT-SIZE:8.0PT;text-align:center;border-right:none'>PRIVATE</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>SCHOOLS</td>
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>CHILD CARE INSTITUTIONS</td>
	<td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;font-weight:bold;'>SCHOOLS</td>
    <td rowspan="1" colspan="2" style='border-left:none;FONT-SIZE:8.0PT;text-align:center;border-right:none;font-weight:bold;'>CHILD CARE INSTITUTIONS</td>
</tr>
<tr style='mso-height-source:userset;height:30.0pt;'> 
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
	<td rowspan="1" colspan="1" style='border-left:none;text-align:center;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>EDUCATORS</td>
    <td rowspan="1" colspan="1" style='border-left:none;text-align:center;border-right:none;vertical-align:middle;FONT-SIZE:7.5PT;font-weight:bold;'>TOTAL NUMBER<BR/>OF HOURS</td>
</tr>
<tr style='mso-height-source:userset;height:23.0pt;'> 
	 <xsl:call-template name="PrintRow">
    <xsl:with-param name="currRowNumber" select="'3A'"/>
    </xsl:call-template> 
</tr>
<tr style='mso-height-source:userset;height:23.0pt;'> 
	<td style='border-left:none;font-size:7.0pt'> 
		B. ESTIMATED TARGET<br/>POPULATION
	</td>
	<xsl:call-template name="PrintRow">
    <xsl:with-param name="currRowNumber" select="'3B'"/>
    </xsl:call-template> </tr>
<tr style='mso-height-source:userset;height:13.0pt;'> 
    <td rowspan = "1" colspan="9" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;font-weight:bold;font-size:9.0pt;'>PART IV - SERVICE TO OTHER GROUPS</td>
</tr>
<tr style='mso-height-source:userset;height:22.0pt;'>
	<td colspan="1" style='border-left:none;font-size:7.0pt'>NO. OF PARENTS AND GUARDIANS RECEIVING NUTRITION EDUCATION</td>
	<td colspan="1" style='border-left:none;'></td>
	<td colspan="7" style='font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;vertical-align:bottom;'> 
		I CERTIFY THAT THE ABOVE INFORMATION IS TRUE AND CORRECT TO THE BEST OF MY KNOWLEDGE.
	</td>		
</tr>
<tr style='mso-height-source:userset;height:22.0pt;'>
	<td colspan="4" style='font-size:7.5pt;border-left:none'> 
		<div align="left">NAME AND TITLE OF PREPARER</div>
	</td>
	<td colspan="3" style='border-left:none;font-size:7.5pt;'> 
		<div align="left">SIGNATURE</div>
	</td>
	<td colspan="2" style='border-right:none;border-left:none;font-size:7.5pt;'> 
		DATE SIGNED			
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</span>
	</td>
</tr>  	
<tr style='mso-height-source:userset;height:22.0pt;'>
	<td colspan="4" style='border-left:none;font-size:7.5pt;'> 
		STAMP DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:7.5pt'> 
		LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
		</span>
	</td>
	<td colspan="2" style='font-size:7.5pt;border-right:none'> 
		LAST UPDATED ON
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
	</td>
</tr>
<tr style='mso-height-source:userset;height:31.0pt;'>
	<td colspan="9" style='border-right:none;border-left:none;font-size:7.5pt;'> 
	REMARKS&#160;
	<span style='font-size:7.0pt;font-weight:bold;'>
	<xsl:value-of select="/Submissions/Submission/Remarks"/>
	</span>
	</td>
</tr>  	 		
<tr style='mso-height-source:userset;height:8pt;'>
	<td colspan="2" style='font-size:6pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="left">FORM FNS-42 (9-82) Previous editions obsolete</div>
	</td>
	<td colspan="5" style='font-size:6pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="left">No further monies or other benefits may be paid out under this program unless this report completed and filed as required by existing</div>
	</td>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none;text-align:right;'> 
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
	</td> 
</tr>  	
<tr style='mso-height-source:userset;height:8pt;'>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none;'> 
		NDB Electronic Version
	</td>
	<td colspan="5" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none;'> 
		<div align="left">Regulations (7 C.F.R. 227)</div>
	</td>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none;text-align:right;'> 
		Page 1 of 1
	</td>
</tr>  	 	
</table>		
</body>
</html>
</xsl:template>
<!--			 printRow 						-->
	<xsl:template name="PrintRow">
	<xsl:param name="currRowNumber"/>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
	</td>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:choose>
			<xsl:when test="$currRowNumber='1A' or $currRowNumber='1B' or $currRowNumber='2A' or $currRowNumber='3A'">
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
			</xsl:when>
		<xsl:otherwise>
			<xsl:attribute name="style">
	    		<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
			</xsl:attribute>
		</xsl:otherwise>
		</xsl:choose>
	</td>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
	</td>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:choose>
			<xsl:when test="$currRowNumber='1A' or $currRowNumber='1B' or $currRowNumber='2A' or $currRowNumber='3A'">
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
			</xsl:when>
		<xsl:otherwise>
			<xsl:attribute name="style">
	    		<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
			</xsl:attribute>
		</xsl:otherwise>
		</xsl:choose>
	</td>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
	</td>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:choose>
			<xsl:when test="$currRowNumber='1A' or $currRowNumber='1B' or $currRowNumber='2A' or $currRowNumber='3A'">
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
			</xsl:when>
		<xsl:otherwise>
			<xsl:attribute name="style">
	    		<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
			</xsl:attribute>
		</xsl:otherwise>
		</xsl:choose>
	</td>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
	</td>
	<td style='border-left:none;font-weight:bold;color:blue;text-align:right;vertical-align:middle;border-right:none;'> 
		<xsl:choose>
			<xsl:when test="$currRowNumber='1A' or $currRowNumber='1B' or $currRowNumber='2A' or $currRowNumber='3A'">
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
			</xsl:when>
		<xsl:otherwise>
			<xsl:attribute name="style">
	    		<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
			</xsl:attribute>
		</xsl:otherwise>
		</xsl:choose>	
	</td>
	 
	</xsl:template>
</xsl:stylesheet>