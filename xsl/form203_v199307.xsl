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
	margin:.5in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:landscape;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:0.5pt;
	border-collapse:collapse;
	table-layout:fixed;
	width:535pt}
tr
	{mso-height-source:userset;
	height:16pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:6pt;
	font-family:Arial, sans-serif;
	border:0.5pt solid #c0c0c0;
	padding:0.5pt;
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
<!--[if gte mso 9]><![endif]-->
</xsl:text>
<xsl:choose>
<xsl:when test="$workbook=1">
<xsl:text disable-output-escaping="yes">
&lt;!--[if gte mso 9]>
&lt;xml&gt;
 &lt;x:WorksheetOptions>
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
       &lt;x:Scale>98&lt;/x:Scale>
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
<table width="731pt">
	<col style="width:43pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:42pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:42pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:42pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:40pt"/>
	<col style="width:42pt"/>
	<col style="width:40pt"/>
	<xsl:call-template name="header"/>
	<xsl:call-template name="body"/>
	<xsl:call-template name="footer"/>
</table>
</body>
</html>
</xsl:template>

<xsl:template name="header">
  <tr style='mso-height-source:userset;height:9pt;'> 
    <td colspan="18" style="text-align:right;border:none;">FORM APPROVED OMB. NO. 0584-0447</td>
  </tr>
  <tr> 
    <td colspan="10" style='font-size:6pt;text-align:center;border:none;border-top:2pt solid;height:10pt;vertical-align:middle;'>U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</td>
    <td colspan="4" style='border-top:2pt solid;border-bottom:none;font-size:7pt;'>STATE AGENCY</td>
    <td colspan="2" style='border-top:2pt solid;border-bottom:none;font-size:7pt;'>7-DIGIT CODE</td>
    <td colspan="2" style='border-right:none;border-top:2pt solid;border-bottom:none;font-size:7pt;'>FISCAL YEAR</td>
  </tr>
  <tr style='height:22.5pt'> 
    <td colspan="10" style='border:none;font-size:11pt;text-align:center;border-bottom:1.2pt solid;font-weight:bold;vertical-align:middle;'>
		WIC FARMERS' MARKET NUTRITION PROGRAM RECIPIENT REPORT</td>
    <td colspan="4" style='border-bottom:1.2pt solid;border-top:none;font-weight:bold;font-size:7pt;'>
       	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/></td>
    <td colspan="2" style='border-bottom:1.2pt solid;border-top:none;font-weight:bold;mso-number-format:"\@";font-size:7pt;'>
    	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
    </td>
    <td colspan="2" style='border-right:none;border-bottom:1.2pt solid;border-top:none;font-weight:bold;font-size:7pt;'>
      	<xsl:if test="/Submissions/Submission/Geographic/@Level!=''" >
    		FY <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
    	</xsl:if>	
  	<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'" >
		, Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
	</xsl:if>
    </td>
  </tr>
  <tr style='height:20pt'> 
	<td colspan="18" style="border:none;font-size:7pt;">INSTRUCTIONS</td>
  </tr>
  <tr style='height:23pt'> 
	<td colspan="9" style='border:none;font-size:7pt;'>HOUSEHOLDS. Enter the total number of households served during the report month. The composition of the household must be identified by category.</td>
	<td colspan="9" style='border:none;font-size:7pt;'>NON-FEDERAL RECIPIENTS. Indicate the number of recipients served using non-Federal funds, including State, local, or private funds for the report month.</td>
  </tr>
  <tr style='height:23pt'>
	<td colspan="9" style='border:none;font-size:7pt;'>RECIPIENTS. Recipients are defined as the number of persons to whom coupons were issued during the report month.</td>
	<td colspan="9" rowspan='2' style='border:none;font-size:7pt;'>TOTAL. If the State agency is serving households, do not include the household number in the total. Under 'total 1' enter the sum of each category (pregnant women, etc.) served for the combined months. Under 'total 2' enter the sum of categories served during each report month. Separate totals should be calculated for Federal and non-Federal recipients.</td>
  </tr>
  <tr style='height:41pt'>
	<td colspan="9" style='border:none;font-size:7pt;'>REPORTING PERIOD. States may have shorter recipient reporting periods than April - November, the months indicated on this form. States not serving recipients during any report month should enter zero for that month.</td>
  </tr>
  <tr style='height:18pt'> 
    <td colspan="9" style='text-align:center;font-size:8pt;vertical-align:middle;border-left:none;font-weight:bold;'>FEDERAL RECIPIENTS</td>
    <td colspan="9" style='text-align:center;font-size:8pt;vertical-align:middle;border-right:none;font-weight:bold;'>NON-FEDERAL RECIPIENTS</td>
  </tr>
  <tr style='height:30pt'> 
    <td style='text-align:center;vertical-align:middle;border-left:none;font-weight:bold;'>MONTHS</td> 
    <td style='text-align:center;vertical-align:middle;'>PREGNANT WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>BREAST-FEEDING WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>POST- PARTUM WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>TOTAL WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>INFANTS</td>
    <td style='text-align:center;vertical-align:middle;'>CHILDREN</td>
    <td style='text-align:center;vertical-align:middle;'>TOTAL<sup>2</sup></td>
    <td style='text-align:center;vertical-align:middle;'>HOUSE- HOLDS</td>
    <td style='text-align:center;vertical-align:middle;'>PREGNANT WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>BREAST-FEEDING WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>POST- PARTUM WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>TOTAL WOMEN</td>
    <td style='text-align:center;vertical-align:middle;'>INFANTS</td>
    <td style='text-align:center;vertical-align:middle;'>CHILDREN</td>
    <td style='text-align:center;vertical-align:middle;'>ELDERLY</td>
    <td style='text-align:center;vertical-align:middle;'>TOTAL<sup>2</sup></td>
    <td style='text-align:center;vertical-align:middle;border-right:none;'>HOUSE- HOLDS</td>  
  </tr>
  </xsl:template>

<xsl:template name="printFormColumn">
	<xsl:param name="currRowNumber"/>
	<xsl:param name="currColNumber"/>
	<xsl:if test ="$currColNumber &lt; 18">
		<xsl:choose>
			<xsl:when test="$currColNumber=4 or $currColNumber=7 or $currColNumber=12 or $currColNumber=16">
				<td style='text-align:right;vertical-align:middle;font-size:7pt;'>
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=$currColNumber]/@Value,'#,##0','number')"/>
				</td>
			</xsl:when>
			<xsl:when test="$currColNumber=17">
				<xsl:if test ="$currRowNumber = 9">
				<td style='text-align:right;vertical-align:middle;border-right:none;font-size:7pt;'>
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=$currColNumber]/@Value,'#,##0','number')"/>
				</td>
				</xsl:if>
				<xsl:if test ="$currRowNumber != 9">
				<td style='text-align:right;vertical-align:middle;font-weight:bold;color:blue;border-right:none;font-size:7pt;'>
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=$currColNumber]/@Value,'#,##0','number')"/>
				</td>
				</xsl:if>
			</xsl:when>
			<xsl:otherwise>
				<xsl:if test ="$currRowNumber = 9">
				<td style='text-align:right;vertical-align:middle;font-size:7pt;'>
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=$currColNumber]/@Value,'#,##0','number')"/>
				</td>
				</xsl:if>
				<xsl:if test ="$currRowNumber != 9">
				<td style='text-align:right;vertical-align:middle;font-weight:bold;color:blue;font-size:7pt;'>
					<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder=$currRowNumber]/Column[@ColumnOrder=$currColNumber]/@Value,'#,##0','number')"/>
				</td>
				</xsl:if>
			</xsl:otherwise>
		</xsl:choose>
	
		<xsl:call-template name="printFormColumn">
    		<xsl:with-param name="currRowNumber" select="$currRowNumber"/>
    		<xsl:with-param name="currColNumber" select="$currColNumber + 1"/>
		</xsl:call-template>
	</xsl:if>
</xsl:template>

<xsl:template name="printFormRow">
	<xsl:param name="currRowNumber"/>
	<xsl:if test ="$currRowNumber &lt; 10">
		<tr style='height:18pt'>
			<td style='border-left:none;vertical-align:middle;font-weight:bold;'>
				<xsl:if test ="$currRowNumber=1">OCTOBER</xsl:if>
				<xsl:if test ="$currRowNumber=2">NOVEMBER</xsl:if>
				<xsl:if test ="$currRowNumber=3">APRIL</xsl:if>
				<xsl:if test ="$currRowNumber=4">MAY</xsl:if>
				<xsl:if test ="$currRowNumber=5">JUNE</xsl:if>
				<xsl:if test ="$currRowNumber=6">JULY</xsl:if>
				<xsl:if test ="$currRowNumber=7">AUGUST</xsl:if>
				<xsl:if test ="$currRowNumber=8">SEPTEMBER</xsl:if>
				<xsl:if test ="$currRowNumber=9">TOTAL<sup>1</sup></xsl:if>
			</td>
		<xsl:call-template name="printFormColumn">
    		<xsl:with-param name="currRowNumber" select="$currRowNumber"/>
    		<xsl:with-param name="currColNumber" select="1"/>
		</xsl:call-template>
		</tr>
		<xsl:call-template name="printFormRow">
    		<xsl:with-param name="currRowNumber" select="$currRowNumber + 1"/>
		</xsl:call-template>
	</xsl:if>
</xsl:template>

  
  <xsl:template name="body">
	<xsl:call-template name="printFormRow">
    	<xsl:with-param name="currRowNumber" select="1"/>
    </xsl:call-template>
  
  <tr style='height:22pt'> 
    <td colspan='3' style='border-left:none;border-bottom:none;font-size:7pt;'>TOTAL VALUE OF COUPONS ISSUED</td>
    <td colspan='4' style='border-bottom:none;font-size:7pt;'>TOTAL VALUE OF COUPONS REDEEMED</td>
    <td colspan='4' style='border-bottom:none;font-size:7pt;'>TOTAL NUMBER OF PARTICIPATING FARMERS</td>
    <td colspan='4' style='border-bottom:none;font-size:7pt;'>TOTAL NUMBER OF PARTICIPATING FARMERS' MARKETS</td>
    <td colspan='3' style='border-right:none;border-bottom:none;font-size:7pt;'>TOTAL NUMBER OF PARTICIPATING FARMSTANDS</td>
  </tr>
  <tr style='height:10pt'>   
    <td colspan='3' style='border-left:none;border-top:none;color:blue;font-weight:bold;text-align:center;font-size:7pt;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan='4' style='color:blue;font-weight:bold;text-align:center;border-top:none;font-size:7pt;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan='4' style='color:blue;font-weight:bold;text-align:center;border-top:none;font-size:7pt;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan='4' style='color:blue;font-weight:bold;text-align:center;border-top:none;font-size:7pt;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan='3' style='border-right:none;border-top:none;color:blue;font-weight:bold;text-align:center;font-size:7pt;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
  </tr>

  </xsl:template>

  <xsl:template name="footer">
  <tr style='height:30pt'> 
    <td colspan="9" style='border-left:none;font-size:7pt;'>SIGNATURE OF AUTHORIZED CERTIFYING OFFICIAL</td>
    <td colspan="7" style='font-size:7pt;'>NAME OF AUTHORIZED CERTIFYING OFFICIAL (Please Print or Type)</td>
    <td colspan="2" style='border-right:none;font-size:7pt;'>DATE<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/SignDate"/></span></td>
  </tr>
  <tr style='height:30pt'> 
    <td colspan="6" style='border-left:none;font-size:7pt;border-bottom:2pt solid;'>STAMP DATE<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/StampDate"/></span></td>
    <td colspan="6" style='border-bottom:2pt solid;font-size:7pt;'>LAST UPDATED BY<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/></span></td>
    <td colspan="6" style='border-right:none;border-bottom:2pt solid;font-size:7pt;'>LAST UPDATED ON<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span></td>
  </tr>
  <tr style='height:10pt;'> 
    <td colspan="10" style='border:none;'>FNS-203 (7-93)</td>
    <td colspan="8" style='border:none;text-align:right;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/></td>
  </tr>
  <tr style='height:10pt;'> 
    <td colspan="16" style='border:none;'>NDB Electronic Version</td>
    <td colspan="2" style='border:none;text-align:right;'>Page 1 of 1</td>
  </tr>
</xsl:template>

</xsl:stylesheet>
