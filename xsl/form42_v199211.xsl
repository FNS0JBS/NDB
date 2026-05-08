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
	margin:.7in .0in .5in .0in;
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
	width:683.0pt}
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
<col style="mso-width-source:userset;width:80.0pt"/>
<col style="mso-width-source:userset;width:56.0pt"/>
<col style="mso-width-source:userset;width:65.0pt"/>
<col style="mso-width-source:userset;width:43.0pt"/>
<col style="mso-width-source:userset;width:85.0pt"/>
<col style="mso-width-source:userset;width:82.0pt"/>
<col style="mso-width-source:userset;width:58.0pt"/>
<col style="mso-width-source:userset;width:65.0pt"/>
<col style="mso-width-source:userset;width:25.0pt"/>
<col style="mso-width-source:userset;width:68.0pt"/>
<col style="mso-width-source:userset;width:56.0pt"/>

<tr style='mso-height-source:userset;height:48.0pt;'> 
    <td colspan="7" style='text-align:left;border-top:none;border-left:none;border-right:none;border-bottom:none;font-size:7.0pt'> 
		Public reporting burden for this collection is estimated to average 14 hours per response, including 
       the time for reviewing instructions, searching<br/>existing data sources, gathering and maintaining the 
       data needed, and completing and reviewing the collection of information. Send comments<br/>
       regarding this burden estimate or any other aspect of this collection of information, including suggestions for reducing this burden,
       to Department<br/>of Agriculture, Clearance Officer, OIRM 404-W, Washington, D.C. 20250; and to the Office of
       Information and Regulatory Affairs, Office of<br/>Management and Budget, Washington, D.C. 20503. 
    </td>
    <td colspan="4" style='text-align:left;font-weight:bold;border-top:none;border-left:none;border-right:none;border-bottom:none;'>
    </td>
</tr>
<tr style='mso-height-source:userset;height:13.1pt;'> 
	<td colspan="11" style='font-size:9.0pt;font-weight:bold;border-top:none;border-left:none;border-right:none;border-bottom:2.0pt solid'> 
		<div align="right">FORM APPROVED OMB NO. 0584-0062</div>
	</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
	<td colspan="6" style='border-bottom:none;border-left:none;text-align:center;font-size:7.5pt;vertical-align:middle;'> 
		U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service
	</td>
	<td rowspan="3" colspan="3" style='font-size:8.0pt;border-bottom:1.2pt solid'>AGENCY CODE
		<span style='font-style:italic;font-weight:bold;'>(7 Digits)</span><br/><br/>
		<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@AgencyId"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
			<br/>
			<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		</span>	
	</td>
	<td rowspan="2" colspan="2" style='font-size:8.0pt;border-right:none'>FISCAL YEAR
	<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
	<br/>

	<span style='font-weight:bold;'>
		<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear)"/>
<xsl:value-of select = "(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear)"/>
		</span>, Revision
	<span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/Revision"/> 
	</span>
	</xsl:if>
	</td>
</tr>
<tr style='mso-height-source:userset;height:15.3pt;'> 
	<td colspan="6" style='font-weight:bold;border-bottom:none;border-top:none;border-left:none;font-size:10.0pt;'> 
		<div align="center">ANNUAL REPORT FOR THE NUTRITION EDUCATION AND TRAINING PROGRAM</div>
	</td>
</tr>
<tr style='mso-height-source:userset;height:47.0pt;'> 
	<td rowspan="1" colspan="3" style='border-top:none;border-left:none;border-bottom:none;border-right:none;font-size:7.0pt;border-bottom:1.2pt solid;'> 
		State Agency: Report is due in the Food and Nutrition<br/> 
		Service (FNS) Regional Office within 90 days after the<br/>
		close of the Fiscal Year. Send original and copy to<br/>
		Regional Administrator, FNS.
	</td>
	<td rowspan="1" colspan="3" style='border-bottom:none;border-top:none;border-left:none;font-size:7.0pt;border-bottom:1.2pt solid;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Regional Office: Enter data in categories I, II, and III<br/>
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;into the Special Nutrition Programs Integrated<br/>
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Information System. Retain original and mail duplicate
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;to NTSD Headquarters, within 120 days after the<br/>
		&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;close of the fiscal year.
	</td>
	<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-bottom:1.2pt solid;'>
		PREPARED BY<br/>
		<xsl:choose> 
			<xsl:when test="$AgencyId !='943'">
				<span style='font-weight:bold;'>
		   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
				<span style='text-decoration:underline;'>
					&#160;&#160;X&#160;&#160;</span>&#160;
				</xsl:if>	
		   		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) =0">
					<span style='text-decoration:underline;'>
					&#160;&#160;&#160;&#160;&#160;&#160;</span>&#160;
				</xsl:if>

					STATE AGENCY<br/>
					___&#160;&#160;FNS REGIONAL OFFICE<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(ROAP)
				</span>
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
				FNS REGIONAL OFFICE<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(ROAP)
				</span>
			</xsl:otherwise>
		</xsl:choose>
	</td>
</tr>
<tr style='mso-height-source:userset;height:32pt;'> 
	<td style='font-size:10.0pt;font-weight:bold;border-left:none;vertical-align:middle;'> 
		CATEGORY
	</td>
	<td style='font-size:8pt;font-weight:bold;vertical-align:middle;'> 
		SCHOOL EDUCATORS
	</td>
	<td style='font-size:8pt;font-weight:bold;vertical-align:middle;'> 
		SCHOOL<br/>FOOD SERVICE<br/>PERSONNEL
	</td>
	<td style='font-size:8pt;font-weight:bold;vertical-align:middle;'> 
		SCHOOLS
	</td>
	<td style='font-size:8pt;font-weight:bold;vertical-align:middle;'> 
		CHILD/ADULT CARE<br/>EDUCATORS
	</td>
	<td style='font-weight:bold;text-align:left;vertical-align:middle;'> 
		FOOD SERVICE<br/>PERSONNEL (C/AC)
	</td>
	<td style='font-weight:bold;vertical-align:middle;'> 
		CHILD/ADULT<br/>CARE SITES
	</td>
	<td colspan="2" style='font-weight:bold;vertical-align:middle;'> 
		SUMMER FOOD SRVC<br/>PRGM SPONSORS
	</td>
	<td style='font-size:8pt;font-weight:bold;vertical-align:middle;'> 
		UNIVERSITIES/<br/>CONTRACTORS
	</td>
	<td style='font-size:8pt;border-right:none;font-weight:bold;text-align:center;vertical-align:middle;'> 
		PARENTS
	</td>
</tr>
<tr style='mso-height-source:userset;height:32pt;'>
	<td style='font-size:10.0pt;font-weight:bold;border-left:none;vertical-align:middle;'> 
		I.&#160;INSTRUCTION
	</td>
	<xsl:call-template name="printRow">
    <xsl:with-param name="currRowNumber" select="1"/>
    </xsl:call-template>
</tr>
<tr style='mso-height-source:userset;height:33.8pt;'>
	<td style='font-size:10.0pt;font-weight:bold;border-bottom:none;border-left:none;'> 
		II.&#160;<span style='text-decoration:underline;'>GRANTS</span><br/>A. NUMBER
	</td>
	<xsl:call-template name="printRow">
    <xsl:with-param name="currRowNumber" select="'2A'"/>
    </xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:33.8pt;'>
	<td style='font-size:10.0pt;font-weight:bold;border-top:none;border-left:none'> 
		<br/>B. AMOUNT ($)
	</td>
	<xsl:call-template name="printRow">
    <xsl:with-param name="currRowNumber" select="'2B'" />
    </xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:11.0pt;'>
	<td colspan="11" style='border-right:none;border-left:none;border-bottom:none'> 
	</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'>
	<td colspan="4" style='font-size:10.0pt;font-weight:bold;border-right:none;border-left:none;border-bottom:none;border-top:none;'> 
		III. PUBLICATIONS DISTRIBUTION (Total No.)
	</td>
	<td colspan="2" style='font-weight:bold;color:blue;text-align:center;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=3]/Column[@ColumnOrder='1']/@Value, '#,##0','number')"/>
	</td>
	<td colspan="5" style='font-weight:bold;border-right:none;border-left:none;border-bottom:none;border-top:none;'> 
	</td>
</tr> 
<tr style='mso-height-source:userset;height:11.0pt;'>
	<td colspan="11" style='border-right:none;border-left:none;border-top:none'> 
	</td>
</tr> 	
<tr style='mso-height-source:userset;height:110pt;'>
	<td colspan="11" style='font-size:10.0pt;font-weight:bold;border-right:none;border-left:none'> 
		<div align="left">IV. KEY ACCOMPLISHMENTS AND OUTCOMES</div>
	</td>
</tr>  
<tr style='mso-height-source:userset;height:17pt;'>
	<td colspan="11" style='font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;vertical-align:bottom;'> 
		I CERTIFY THAT THE ABOVE INFORMATION IS TRUE AND CORRECT TO THE BEST OF MY KNOWLEDGE.
	</td>		
</tr>
<tr style='mso-height-source:userset;height:25pt;'>
	<td colspan="4" style='font-size:8.0pt;border-left:none'> 
		<div align="left">NAME AND TITLE OF PREPARER </div>
	</td>
	<td colspan="3" style='border-left:none'> 
		<div align="left">SIGNATURE</div>
	</td>
	<td colspan="4" style='border-right:none;border-left:none'> 
		DATE SIGNED			
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</span>
	</td>
</tr>  	
<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="4" style='border-left:none'> 
		STAMP DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:8.0pt'> 
		LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
		</span>
	</td>
	<td colspan="4" style='font-size:8.0pt;border-right:none'> 
		LAST UPDATED ON
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
	</td>
</tr>    		
<tr style='mso-height-source:userset;height:8pt;'>
	<td colspan="3" style='font-size:6pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="left">FORM FNS-42 (11-92) Previous editions obsolete</div>
	</td>
	<td colspan="6" style='font-size:6pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="left">No further monies or other benefits may be paid out under this program unless this report completed and filed as required by existing</div>
	</td>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none;text-align:right;'> 
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
	</td> 
</tr>  	
<tr style='mso-height-source:userset;height:8pt;'>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none;'> 
		NDB Electronic Version
	</td>
	<td colspan="6" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none;'> 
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
	<xsl:template name="printRow">
	<xsl:param name="currRowNumber"/>
	<td style='font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
	</td>
	<td style='font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
	</td>
	<td style='font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
	</td>
	<td style='font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
	</td>
	<td style='font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
	</td>
	<td style='font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
	</td>
	<td colspan="2" style='font-weight:bold;color:blue;text-align:right;vertical-align:middle;'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
	</td>
	<xsl:choose>
		<xsl:when test="$currRowNumber=1">
			<td> 
				<xsl:attribute name="style">
	    			<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
				</xsl:attribute>
			</td>
			<td style='border-right:none;font-weight:bold;text-align:right;vertical-align:middle;color:blue;'> 
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
			</td>
		</xsl:when>
		<xsl:otherwise>
			<td style='border-right:none;font-weight:bold;text-align:right;vertical-align:middle;font-weight:bold;color:blue;'> 
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
			</td>
			<td> 
				<xsl:attribute name="style">
	    			<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
				</xsl:attribute>
			</td>
		</xsl:otherwise>
	</xsl:choose>	
	</xsl:template>
</xsl:stylesheet>