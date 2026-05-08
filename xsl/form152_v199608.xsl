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
<xsl:variable name = "totalPage"><xsl:value-of select="ceiling((count(/Submissions/Submission/SubmissionData/Row[@RowOrder=2]) + 5 ) div 27)"/></xsl:variable> 
<xsl:variable name = "page1Rows">22</xsl:variable>
<xsl:variable name = "page2Rows">27</xsl:variable>

<xsl:template name="ExcelPageBreaks">
	<xsl:param name="currPageNumber"/>
	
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
	       <xsl:value-of select="37 * $currPageNumber - 3"/>
	<xsl:text disable-output-escaping="yes">
	       &lt;/x:Row>
	      &lt;/x:RowBreak>
	</xsl:text>
	<xsl:if test="$currPageNumber = $totalPage - 1">
		<xsl:text disable-output-escaping="yes">
	     &lt;/x:RowBreaks>
	    &lt;/x:PageBreaks>
		</xsl:text>
	</xsl:if>
	<xsl:if test="$currPageNumber &lt; $totalPage - 1">
		<xsl:call-template name="ExcelPageBreaks">
			<xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
		</xsl:call-template>  
	</xsl:if>
</xsl:template>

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
	padding:1pt;
	border-collapse: collapse;
	table-layout:fixed;
	}
tr
	{mso-height-source:userset;
	height:14pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:7pt;
	font-family:Arial, sans-serif;
	border:0.5pt solid #c0c0c0;
	padding:1pt;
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
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
       &lt;x:PaperSizeIndex>5&lt;/x:PaperSizeIndex>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
          </xsl:text>

<xsl:call-template name="ExcelPageBreaks">
	<xsl:with-param name="currPageNumber" select="1"/>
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

<body>
<table width = "890pt" >
	<col style="width:85pt"/>
	<col style="width:30pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	<col style="width:60pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	<col style="width:110pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	<col style="width:55pt"/>
	
	<xsl:call-template name="header1"/>
	<xsl:call-template name="columnHeader"/>
	<xsl:call-template name="printRow"/>
	<xsl:call-template name="footer1"/>
	<xsl:if test="(count(/Submissions/Submission/SubmissionData/Row[@RowOrder=2])- $page1Rows) mod $page2Rows !=0">
		  <tr style='height:9pt;'> 
			<td colspan="12" style='border:none;border-top:2.0pt solid;'>FORM FCS-152 (8-96)</td>
			<td colspan="3" style='border:none;border-top:2.0pt solid;text-align:right;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/></td>
		</tr>
		<tr style='height:9pt;'> 
			<td colspan="12" style='border:none;'>NDB Electronic Version</td>
			<td colspan="3" style='border:none;text-align:right;'>Page <xsl:value-of select="$totalPage"/> of <xsl:value-of select="$totalPage"/></td>
		</tr>
		<tr style='height:9pt;'>
    			<td colspan="15" style='border:none;'></td>
  		</tr>
  		<tr style='height:9pt;'>
    			<td colspan="2" style='border:none;'><sup>1</sup>&#160; Food Loass Reason Code: </td>
    			<td colspan="13" style='border:none;'> A - After consignee receipt were found to have concealed damage</td>
  		</tr>
  		<tr style='height:9pt;'>
    			<td colspan="2" style='border:none;'></td>
    			<td colspan="13" style='border:none;'> B - Were damaged during transit from the state warehouse to the local site</td>
  		</tr>
  		<tr style='height:9pt;'>
    			<td colspan="2" style='border:none;'></td>
    			<td colspan="13" style='border:none;'> C - Were found to be out of condition or unfit for human consumption</td>
  		</tr>
  		<tr style='height:9pt;'>
    			<td colspan="2" style='border:none;'></td>
    			<td colspan="13" style='border:none;'> D - Were known to have been stolen or lost due to fraud, misuse or embezzlement</td>
  		</tr>
	</xsl:if>
</table>
</body>
</html>
</xsl:template>

<xsl:template name="pagebreak">
  <PageBreaks/>
  <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'> 
    <td colspan="15" style='border:none;'></td>
  </tr>
</xsl:template>

<xsl:template name="header1">
  <tr style='height:8pt;'> 
    <td colspan="15" style="text-align:right;border:none;font-size:6pt;">FORM APPROVED OMB NO. 0584-0293</td>
  </tr>
  <tr style='height:45pt;'> 
    <td colspan="5" style='font-size:6pt;text-align:center;border-left:none;border-top:2.0pt solid;border-bottom:1.2pt solid;'>U.S. DEPARTMENT OF AGRICULTURE<br/>FOOD AND CONSUMER SERVICE<br/>
		<span style='font-weight:bold;font-size:10pt;'>MONTHLY DISTRIBUTION OF DONATED<br/>FOODS TO FAMILY UNITS</span></td>
	<td colspan="10" style='font-size:7pt;border-right:none;border-top:2.0pt solid;border-bottom:1.2pt solid;'>Public reporting burden for this collection of
information is estimated to average 2.5 hours per response, including the time for reviewing instructions, searching existing data sources, gathering and
maintaining the data needed, and completing and reviewing the collection of information. Send comments regarding this burden estimate or any other aspect of this
collection of information, including suggestions for reducing this burden, to Department of Agriculture, Clearance Officer, OIRM, P.O. Box 7630, Washington, D.C. 20250.</td>
  </tr>
  <tr style='height:21pt;'> 
    <td colspan="5" style='border-left:none;'>1. HOUSEHOLDS CERTIFIED: <span style='color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></span></td>
    <td colspan="3">3. NUMBER OF PARTICIPANTS: <span style='color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData//Row[@RowOrder='1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></span></td>
    <td colspan="4" rowspan='2'>5. NAME OF SDA/ITO<br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>&#160;
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/></span>
    </td>
    <td colspan="3" style='border-right:none;'>6. DA CODE<br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/DistributionAgency/@AgencyId"/></span></td>
  </tr>
  <tr style='height:21pt;'>
    <td colspan="5" style='border-left:none;'>2. HOUSEHOLDS PARTICIPATING: <span style='color:blue;font-weight:bold;'><xsl:value-of select="format-number(/Submissions/Submission/SubmissionData//Row[@RowOrder='1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></span></td>
    <td colspan="3">4. STATE <br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/></span></td>
    <td colspan="3" style='border-right:none;'>7. REPORT MONTH<br/>&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
				<xsl:if test="/Submissions/Submission/Time/@Level='Quarter'" >
					<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/> Q<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
				</xsl:if>	
	<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description"/></span>
	<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency' and /Submissions/Submission/Time/@Level='Month'" >
		, Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
	</xsl:if>
	</td>
  </tr>
  </xsl:template>
  
  <xsl:template name="header2">
  <tr style='height:8pt;'> 
    <td colspan="15" style="text-align:right;border:none;font-size:6pt;">FORM APPROVED OMB NO. 0548-0293</td>
  </tr>
  <tr style='height:21pt;'> 
    <td colspan='5' style='border-left:none;border-top:2.0pt solid;'>SDA/ITO<br/><span style='font-weight:bold;'>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>&#160;
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/></span></td>
    <td colspan="5" style='border-top:2.0pt solid;'>DA CODE<br/><span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/DistributionAgency/@AgencyId"/></span></td>
    <td colspan="5" style='border-right:none;border-top:2.0pt solid;'>REPORT MONTH<br/><span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
				<xsl:if test="/Submissions/Submission/Time/@Level='Quarter'" >
					<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/> Q<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
				</xsl:if>
	<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description"/></span>
	<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency' and /Submissions/Submission/Time/@Level='Month'" >
		, Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
	</xsl:if>
    </td>
  </tr>
  </xsl:template>
  
  <xsl:template name="columnHeader">
  <tr style='height:11pt;'> 
	<td colspan="3" style="border-left:none;text-align:center;font-weight:bold;font-size:8pt">8. USDA COMMODITY</td>
	<td colspan="4" style='text-align:center;font-weight:bold;font-size:8pt'>9. RECEIPTS</td>
    <td colspan="5" style='text-align:center;font-weight:bold;font-size:8pt'>10. WITHDRAWALS</td>
    <td colspan="3" style='text-align:center;font-weight:bold;border-right:none;font-size:8pt'>11. INVENTORY</td>
  </tr>
  <tr style='height:45pt;'> 
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;border-left:none;'>COMMODITY</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>CODE</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>REPORTING UNIT</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>AMOUNT ON HAND FIRST OF MONTH</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>AMOUNT RECEIVED</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>AMOUNT REDONATED IN</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>TOTAL AMOUNT AVAILABLE DURING MONTH<br/><span style='font-size:5pt'>(9a)+(9b)+(9c) =</span></td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>AMOUNT ISSUED</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>AMOUNT REDONATED OUT</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>AMOUNT USED FOR NUTRITION EDUCATION</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>FOOD LOSS <sup>1</sup></td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>TOTAL WITH-<br/>DRAWALS<br/><span style='font-size:5pt'>(10a)+(10b)<br/>(10c)+(10d) =</span></td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>BOOK INVENTORY<br/>END OF<br/>MONTH<br/><span style='font-size:5pt'>(9d)-(10e) =</span></td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;'>PHYSICAL<br/>INVENTORY<br/>END OF MONTH</td>
	<td style='font-size:6pt;border-bottom:none;vertical-align:middle;text-align:center;padding:0pt;border-right:none;'>ADJUST-<br/>MENTS<br/>POSITIVE/<br/>NEGATIVE<br/><span style='font-size:5pt'>11A -/+ 11B =</span></td>
  </tr>
  <tr style='height:9pt;'>
	<td style='border-top:none;text-align:center;padding:0pt;border-left:none;'>(8a)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(8b)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(8c)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(9a)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(9b)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(9c)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(9d)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(10a)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(10b)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(10c)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(10d)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(10e)</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(11a)=</td>
	<td style='border-top:none;text-align:center;padding:0pt;'>(11b)</td>
	<td style='border-top:none;text-align:center;padding:0pt;border-right:none;'>(11c)</td>
  </tr>
  </xsl:template>
  
<xsl:template name="footer1">
  <tr style='height:24pt;'> 
    <td colspan="5" style='border-left:none;'>I certify that this report is true and correct to the best of my knowledge and belief.</td>
    <td colspan="5" >12. SIGNATURE OF APPROVING OFFICIAL<span style='font-weight:bold;'></span></td>
    <td colspan="3" >13. TITLE<span style='font-weight:bold;'></span></td>
    <td colspan="2" style='border-right:none;'>14. DATE<span style='font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/SignDate"/></span></td>
  </tr>
  <tr style='height:28pt;'> 
    <td colspan="10" style='border-left:none;'>REMARKS<br/><xsl:value-of select="/Submissions/Submission/Remarks"/></td>
    <td colspan="1" >STAMP DATE<span style='font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/StampDate"/></span></td>
    <td colspan="2" >LAST UPDATED BY:<span style='font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/></span></td>
    <td colspan="2" style='border-right:none;'>LAST UPDATED ON<span style='font-weight:bold;'><br/><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span></td>
  </tr>
</xsl:template>

<xsl:template name="footer2">
  <xsl:param name="currRowNumber"/>
  <tr style='height:9pt;'> 
    <td colspan="12" style='border:none;border-top:2.0pt solid;'>FORM FCS-152 (8-96)</td>
    <td colspan="3" style='border:none;border-top:2.0pt solid;text-align:right;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/></td>
  </tr>
  <tr style='height:9pt;'> 
    <td colspan="12" style='border:none;'>NDB Electronic Version</td>
    <td colspan="3" style='border:none;text-align:right;'>Page <xsl:value-of select="ceiling(($currRowNumber + 5 ) div 27)"/> of <xsl:value-of select="$totalPage"/></td>
  </tr>
</xsl:template>

<xsl:template name="printRow">
  <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowOrder = 2]">
	<xsl:if test="(position() - $page1Rows) mod $page2Rows = 1">
		<xsl:call-template name="header2"/>
		<xsl:call-template name="columnHeader"/>
	</xsl:if>
	<tr> 
		<td style='border-left:none;'><xsl:value-of select="@Description1"/></td>
		<td><xsl:value-of select="@LookupId"/></td>
		<td><xsl:value-of select="@Description2"/></td>
		<td style='text-align:right;'><xsl:value-of select="format-number(Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;'><xsl:value-of select="format-number(Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(Column[@ColumnOrder='7']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;'>
		<xsl:if test="string-length(Column[@ColumnOrder='8']/@Value)!=0">
			<xsl:value-of select="format-number(Column[@ColumnOrder='8']/@Value,'#,##0','number')"/>
			(<xsl:if test="string-length(Column[@ColumnOrder='9']/@Value)!=0">
				A:<xsl:value-of select="format-number(Column[@ColumnOrder='9']/@Value,'#,##0','number')"/>
			</xsl:if>	
			<xsl:if test="string-length(Column[@ColumnOrder='10']/@Value)!=0">
				B:<xsl:value-of select="format-number(Column[@ColumnOrder='10']/@Value,'#,##0','number')"/>
			</xsl:if>
			<xsl:if test="string-length(Column[@ColumnOrder='11']/@Value)!=0">
				C:<xsl:value-of select="format-number(Column[@ColumnOrder='11']/@Value,'#,##0','number')"/>
			</xsl:if>
			<xsl:if test="string-length(Column[@ColumnOrder='12']/@Value)!=0">
				D:<xsl:value-of select="format-number(Column[@ColumnOrder='12']/@Value,'#,##0','number')"/>
			</xsl:if>)
		</xsl:if>
		</td>
		<td style='text-align:right;'><xsl:value-of select="format-number(Column[@ColumnOrder='13']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;'><xsl:value-of select="format-number(Column[@ColumnOrder='14']/@Value,'#,##0','number')"/></td>
		<td style='text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(Column[@ColumnOrder='15']/@Value,'#,##0','number')"/></td>
		<td style='border-right:none;text-align:right;color:blue;font-weight:bold;'><xsl:value-of select="format-number(Column[@ColumnOrder='16']/@Value,'#,##0','number')"/></td>
	</tr>
	<xsl:if test="position() = $page1Rows">
		<xsl:call-template name="footer1"/>
		<xsl:call-template name="footer2">
			<xsl:with-param name="currRowNumber" select="position()"/>
		</xsl:call-template>
		<xsl:call-template name="pagebreak"/>
	</xsl:if>
	<xsl:if test="(position() - $page1Rows) mod $page2Rows = 0 and position() > $page1Rows and position() &lt; count(/Submissions/Submission/SubmissionData/Row[@RowOrder=2])">
		<xsl:call-template name="footer1"/>
		<xsl:call-template name="footer2">
			<xsl:with-param name="currRowNumber" select="position()"/>
		</xsl:call-template>
		<xsl:call-template name="pagebreak"/>
	</xsl:if>
  </xsl:for-each> 
</xsl:template>
  

</xsl:stylesheet>
