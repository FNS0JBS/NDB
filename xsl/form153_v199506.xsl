<?xml version="1.0" ?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" xmlns:msxsl="urn:schemas-microsoft-com:xslt" xmlns:xa="urn:schemas-microsoft-com:xml-analysis:mddataset" xmlns:ndb="ndb" xmlns:ms="urn:schemas-microsoft-com:xslt" xmlns:dt="urn:schemas-microsoft-com:datatypes" version="1.0">
	<xsl:output method='html' />
	<xsl:param name="workbook"/>
	<xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' />
	<xsl:variable name="totalPage">
		<xsl:value-of select="ceiling((count(/Submissions/Submission/SubmissionData/Row[@RowOrder=2]) + 4 ) div 28)" />
	</xsl:variable>
	<xsl:variable name="page1Rows">24</xsl:variable>
	<xsl:variable name="page2Rows">28</xsl:variable>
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
		<xsl:value-of select="44 * $currPageNumber + 0" />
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
				<xsl:with-param name="currPageNumber" select="$currPageNumber + 1" />
			</xsl:call-template>
		</xsl:if>
	</xsl:template>
	<xsl:template match='/'>
		<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
			<head>
				<meta http-equiv="Content-Type" content="text/html; charset=UTF-8" />
				<meta name="ProgId" content="Excel.Sheet" />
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
	height:13.5pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:6pt;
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
       &lt;x:Scale>92&lt;/x:Scale>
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
			<body>
				<table width="965pt">
					<col style="width:87pt" />
					<col style="width:23pt" />
					<col style="width:55pt" />
					<col style="width:25pt" />
					<col style="width:25pt" />
					<col style="width:50pt" />
					<col style="width:50pt" />
					<col style="width:25pt" />
					<col style="width:25pt" />
					<col style="width:35pt" />
					<col style="width:15pt" />
					<col style="width:50pt" />
					<col style="width:15pt" />
					<col style="width:35pt" />
					<col style="width:30pt" />
					<col style="width:15pt" />
					<col style="width:85pt" />
					<col style="width:45pt" />
					<col style="width:35pt" />
					<col style="width:15pt" />
					<col style="width:90pt" />
					<col style="width:70pt" />
					<col style="width:15pt" />
					<col style="width:50pt" />
					<xsl:call-template name="header1" />
					<xsl:call-template name="columnHeader" />
					<xsl:call-template name="printRow" />
					<xsl:call-template name="footer1" />
					<xsl:if test="(count(/Submissions/Submission/SubmissionData/Row[@RowOrder=2])- $page1Rows) mod $page2Rows !=0">
						<tr style='height:9pt;'>
							<td colspan="18" style='border:none;border-top:2.0pt solid;'>FORM FNS-153 (6-95)</td>
							<td colspan="6" style='border:none;border-top:2.0pt solid;text-align:right;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime" /></td>
						</tr>
						<tr style='height:9pt;'>
							<td colspan="18" style='border:none;'>NDB Electronic Version</td>
							<td colspan="6" style='border:none;text-align:right;'>Page <xsl:value-of select="$totalPage" /> of <xsl:value-of select="$totalPage" /></td>
						</tr>
						<tr style='height:12pt;'>
							<td colspan="24" style='border:none;'></td>
						</tr>
						<tr style='height:9pt;'>
							<td colspan="2" style='font-size:7pt;border:none;'><sup>1</sup>&#160; Food Gain/Loss Reason Code:</td>
							<td colspan="22" style='font-size:7pt;border:none;'> U - Unit for Human Consumption</td>
						</tr>
						<tr style='height:9pt;'>
							<td colspan="2" style='font-size:7pt;border:none;'></td>
							<td colspan="22" style='font-size:7pt;border:none;'> B - Bad or Damaged</td>
						</tr>
						<tr style='height:9pt;'>
							<td colspan="2" style='font-size:7pt;border:none;'></td>
							<td colspan="22" style='font-size:7pt;border:none;'> E - Reporting Error</td>
						</tr>
						<tr style='height:9pt;'>
							<td colspan="2" style='font-size:7pt;border:none;'></td>
							<td colspan="22" style='font-size:7pt;border:none;'> R - Returns</td>
						</tr>
						<tr style='height:9pt;'>
							<td colspan="2" style='font-size:7pt;border:none;'></td>
							<td colspan="22" style='font-size:7pt;border:none;'> O - Other</td>
						</tr>
					</xsl:if>
				</table>
			</body>
		</html>
	</xsl:template>
	<xsl:template name="pagebreak">
		<PageBreaks />
		<tr style='mso-height-source:userset;height:0.1pt;page-break-after: always; '>
			<td colspan="24" style='border:none;'></td>
		</tr>
	</xsl:template>
	<xsl:template name="header1">
		<tr style='height:9pt;'>
			<td colspan="24" style="text-align:right;border:none;">FORM APPROVED OMB NO. 0584-0293</td>
		</tr>
		<tr style='height:8pt;'>
			<td colspan="24" style='font-size:6pt;text-align:center;border:none;border-top:2.0pt solid #c0c0c0;'>U.S. DEPARTMENT OF AGRICULTURE - FOOD AND CONSUMER SERVICE</td>
		</tr>
		<tr style='height:26pt;'>
			<td colspan="24" style='text-align:center;border:none;border-bottom:1.2pt solid #c0c0c0;font-weight:bold;font-size:9pt;'>MONTHLY REPORT OF THE COMMODITY SUPPLEMENTAL FOOD PROGRAM AND QUARTERLY ADMINISTRATIVE FINANCIAL<br />STATUS REPORT</td>
		</tr>
		<tr style='height:18pt;'>
			<td rowspan="2" colspan="2" style='border-left:none;'>1. REPORTING MONTH AND YEAR: <br />&#160;&#160;&#160;&#160;<span style='font-weight:bold;'>
				<xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
				<xsl:if test="/Submissions/Submission/Time/@Level='Quarter'" >
					<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/> Q<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
				</xsl:if>
				<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description"/></span>
				<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency' and /Submissions/Submission/Time/@Level='Month'" >
					, Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
				</xsl:if></td>
			<td colspan="2" style='border-bottom:none;'>3. TYPE OF SUBMISSION</td>
			<td colspan="17" style='font-weight:bold;text-align:center;vertical-align:middle;font-weight:bold;font-size:7pt;'>4. NUMBER OF PARTICIPANTS</td>
			<td colspan="3" style='font-weight:bold;text-align:center;border-right:none;vertical-align:middle;font-weight:bold;font-size:7pt;'>5. REPORTING MEASUREMENTS</td>
		</tr>
		<tr style='height:12pt;'>
			<td colspan="2" rowspan='3' style='text-align:bottom;border-top:none;'>&#160;&#160;&#160;(A)__INITIAL<br />&#160;&#160;&#160;(B)__LATEST REV.<br />&#160;&#160;&#160;(C)__CLOSEOUT<br />&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;INVENTORY</td>
			<td colspan="2" rowspan="2" style='text-align:center;padding:0pt;'>INFANTS<br />(0-3) MONTHS<br />(A)</td>
			<td colspan="2" rowspan="2" style='text-align:center;padding:0pt;'>INFANTS<br />(4-12) MONTHS<br />(B)</td>
			<td colspan="2" rowspan="2" style='text-align:center;padding:0pt;'>CHILDREN<br />(1-2) YEARS<br />(C)</td>
			<td colspan="2" rowspan="2" style='text-align:center;padding:0pt;'>CHILDREN<br />(3-6) YEARS<br />(D)</td>
			<td colspan="4" rowspan="2" style='text-align:center;padding:0pt;'>PREGNANT/BREAST<br />FEEDING WOMEN<br />(E)</td>
			<td colspan="1" rowspan="2" style='text-align:center;padding:0pt;'>POST PARTUM<br />WOMEN<br />(F)</td>
			<td colspan="3" rowspan="2" style='text-align:center;padding:0pt;'>TOTAL NO. PART.<br />(4A+B+C+D+E+F)<br />(G)</td>
			<td colspan="1" rowspan="2" style='text-align:center;padding:0pt;'>TOTAL NO. OF<br />ELDERLY PART.<br />(H)</td>
			<td colspan="1" rowspan="2" style='text-align:center;vertical-align:middle;border-bottom:none;'>(A) CASES</td>
			<td colspan="2" rowspan="2" style='text-align:center;vertical-align:middle;border-right:none;border-bottom:none;'>(B) UNITS</td>
		</tr>
		<tr style='height:13pt;'>
			<td rowspan="2" colspan="2" style="border-left:none;">2A. ST AGENCY NAME:<br /><span style='font-weight:bold;'>
				<xsl:value-of select="/Submissions/Submission/Geographic/Agency/@AgencyId"/>&#160;
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>				</span></td>
		</tr>
		<tr style='height:17pt;'>
			<td colspan="2" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')" />
			</td>
			<td colspan="2" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')" />
			</td>
			<td colspan="2" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')" />
			</td>
			<td colspan="2" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='4']/@Value,'#,##0','number')" />
			</td>
			<td colspan="4" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='5']/@Value,'#,##0','number')" />
			</td>
			<td colspan="1" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='6']/@Value,'#,##0','number')" />
			</td>
			<td colspan="3" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='7']/@Value,'#,##0','number')" />
			</td>
			<td colspan="1" style='text-align:right;font-size:7pt;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='8']/@Value,'#,##0','number')" />
			</td>
			<td colspan="1" style='text-align:center;border-top:none;'>&#160;</td>
			<td colspan="2" style='text-align:center;border-right:none;border-top:none;'>&#160;</td>
		</tr>
		<tr style='height:17pt;'>
			<td colspan="2" style="border-left:none;">2B. DA CODE: <span style='font-weight:bold;'>
					<xsl:value-of select="/Submissions/Submission/DistributionAgency/@AgencyId" />
				</span></td>
			<td colspan="22" style='text-align:center;vertical-align:middle;border-right:none;font-weight:bold;font-size:7pt;'>STATE AND LOCAL DATA</td>
		</tr>
	</xsl:template>
	<xsl:template name="header2">
		<tr style='height:10pt;'>
			<td colspan='6' rowspan='2' style='font-size:8pt;border-left:none;text-align:center;vertical-align:middle;font-weight:bold;border-top:2.0pt solid;border-bottom:1.2pt solid;'>MONTHLY REPORT OF COMMODITY SUPPLEMENTAL<br />FOOD PROGRAM STATE AND LOCAL INVENTORY</td>
			<td colspan="5" style='font-size:7pt;border-bottom:none;border-top:2.0pt solid;'>REPORTING MONTH AND YEAR:</td>
			<td colspan="7" style='font-size:7pt;border-bottom:none;border-top:2.0pt solid;'>STATE AGENCY NAME:</td>
			<td colspan="6" style='font-size:7pt;border-right:none;border-bottom:none;border-top:2.0pt solid;'>REPORTING MEASUREMENT: </td>
		</tr>
		<tr style='height:23pt;'>
			<td colspan="5" style='font-size:7pt;border-top:none;border-bottom:1.2pt solid;'>
				<b><xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
				<xsl:if test="/Submissions/Submission/Time/@Level='Quarter'" >
					<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/> Q<xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
				</xsl:if>
				<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description"/>
				</b><xsl:if test="/Submissions/Submission/Geographic/@Level='Agency' and /Submissions/Submission/Time/@Level='Month'" >
					, Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
				</xsl:if>
			</td>
			<td colspan="7" style='font-size:7pt;font-weight:bold;border-top:none;border-bottom:1.2pt solid;'>
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
				<xsl:value-of select="/Submissions/Submission/Geographic/Agency/@AgencyId"/>&#160;
				<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>			</td>
			<td colspan="6" style='font-size:7pt;border-right:none;border-top:none;border-bottom:1.2pt solid;text-align:center;vertical-align:middle;'>CASES (&#160;&#160;&#160;)&#160;&#160;&#160;OR&#160;&#160;&#160;UNITS (&#160;&#160;&#160;)</td>
		</tr>
		<tr style='height:17pt;'>
			<td colspan="24" style='font-size:7pt;border:none;text-align:center;vertical-align:middle;font-weight:bold;font-size:7pt;'>STATE AND LOCAL DATA</td>
		</tr>
	</xsl:template>
	<xsl:template name="columnHeader">
		<tr style='height:9pt;'>
			<td rowspan="2" style='border-left:none;font-weight:bold;border-bottom:none;'>6 . </td>
			<td rowspan="2" style='font-weight:bold;border-bottom:none;'>6A . </td>
			<td rowspan="2" style='font-weight:bold;border-bottom:none;'>6B . </td>
			<td rowspan="2" colspan="2" style='font-weight:bold;border-bottom:none;'>7 . </td>
			<td rowspan="2" style='font-weight:bold;border-bottom:none;'>8 . </td>
			<td rowspan="2" style='font-weight:bold;border-bottom:none;'>9 . </td>
			<td rowspan="2" colspan="2" style='font-weight:bold;border-bottom:none;'>10 . </td>
			<td colspan="3" style='font-weight:bold;border-bottom:none;'>11 . </td>
			<td colspan="6" style='font-weight:bold;border-bottom:none;'>12 . </td>
			<td rowspan="2" colspan="2" style='font-weight:bold;border-bottom:none;'>13 . </td>
			<td colspan="3" style='font-weight:bold;border-bottom:none;'>14 . </td>
			<td style='font-weight:bold;border-bottom:none;border-right:none;'>15 . </td>
		</tr>
		<tr style='height:10pt;'>
			<td colspan="3" style='font-weight:bold;border-top:none;text-align:center;'>COMMODITY ISSUANCE</td>
			<td colspan="6" style='font-weight:bold;border-top:none;text-align:center;'>COMMODITY ACTIVITY</td>
			<td colspan="3" style='font-weight:bold;border-top:none;text-align:center;'>ADJUSTMENTS</td>
			<td rowspan="3" style='border-top:none;border-right:none;text-align:center;vertical-align:middle;'>STATE &#38;<br />LOCAL<br />ENDING<br />INVENTORY<br /><span style='font-size:5pt;'>((10-13) +OR-<br />14A and B = 15)</span></td>
		</tr>
		<tr style='height:18pt;'>
			<td rowspan="2" style='border-top:none;border-left:none;text-align:center;vertical-align:middle;'>COMMODITY<br />NAME</td>
			<td rowspan="2" style='border-top:none;border-left:none;text-align:center;vertical-align:middle;'>CODE</td>
			<td rowspan="2" style='border-top:none;border-left:none;text-align:center;vertical-align:middle;'>PACK<br />SIZE</td>
			<td rowspan="2" colspan="2" style='border-top:none;border-left:none;text-align:center;vertical-align:middle;'>STATE &#38;<br />LOCAL<br />BEGINNING<br />INVENTORY</td>
			<td rowspan="2" style='border-top:none;border-left:none;text-align:center;vertical-align:middle;'>RECEIPTS</td>
			<td rowspan="2" style='border-top:none;border-left:none;text-align:center;vertical-align:middle;'>REDONA-<br />TIONS<br />IN</td>
			<td rowspan="2" colspan="2" style='border-top:none;border-left:none;text-align:center;vertical-align:middle;'>TOTAL<br />INVENTORY<br />AVAILABLE<br /><span style='font-size:5pt;'>(7+8+9=10)</span></td>
			<td colspan="3" style='text-align:center;vertical-align:middle;'>TOTAL NUMBER<br />ISSUED TO:</td>
			<td rowspan="2" colspan="2" style='text-align:center;vertical-align:middle;'>TOTAL<br />NUMBER<br />ISSUED<br /><span style='font-size:5pt;'>(11A+B=12)</span><br />(A)</td>
			<td rowspan="2" colspan="2" style='text-align:center;vertical-align:middle;'>REDONA-<br />TIONS<br />OUT<br />(B)</td>
			<td rowspan="2" style='text-align:center;vertical-align:middle;'>FOOD<br />&#160; LOSS <sup>1</sup><br />(C)</td>
			<td rowspan="2" style='text-align:center;vertical-align:middle;'>FOOD<br />DEMON-<br />STRATIONS<br />(D)</td>
			<td rowspan="2" colspan="2" style='border-top:none;text-align:center;vertical-align:middle;'>TOTAL<br />ACTIVITY<br /><span style='font-size:5pt;'>(12A+B<br />C+D=13)</span></td>
			<td rowspan="2" style='text-align:center;vertical-align:middle;'>POSITIVE <sup>1</sup><br />(A)</td>
			<td rowspan="2" colspan="2" style='text-align:center;vertical-align:middle;'>NEGATIVE <sup>1</sup><br />(B)</td>
		</tr>
		<tr style='height:25pt;'>
			<td colspan="2" style='font-size:5pt;text-align:center;vertical-align:middle;'>W-I-C<br />(A)</td>
			<td style='font-size:5pt;text-align:center;vertical-align:middle;'>ELDERLY<br />(B)</td>
		</tr>
	</xsl:template>
	<xsl:template name="footer1">
		<tr style='height:27pt;'>
			<td colspan="24" style='border-left:none;border-right:none;'>16. REMARKS (Provide Explanation as requested by Instruction.) (Attach Additional Sheets as Deemed Necessary.)<br /><xsl:value-of select="/Submissions/Submission/Remarks" /></td>
		</tr>
		<tr style='height:23pt;'>
			<td colspan="3" style='border-left:none;font-size:7pt;'>17. SIGNATURE</td>
			<td colspan="3" style='font-size:7pt;'>18. TITLE</td>
			<td colspan="3" style='font-size:7pt;'>19. DATE: <br />&#160;&#160;&#160;&#160;&#160;&#160;<span style='font-weight:bold;font-size:7pt;'>
					<xsl:value-of select="/Submissions/Submission/SignDate" />
				</span></td>
			<td colspan="3" style='border-bottom:none;font-weight:bold;font-size:7pt;'>20 . </td>
			<td colspan="4" style='text-align:center;vertical-align:middle;'><B>OUTLAYS</B><br />(A)</td>
			<td colspan="2" style='text-align:center;vertical-align:middle;'><B>UNLIQ. OBLIGATION</B><br />(B)</td>
			<td colspan="3" style='text-align:center;vertical-align:middle;'><B>TOTAL</B><br />(C)</td>
			<td colspan="3" style='text-align:center;vertical-align:middle;padding:0pt;border-right:none;'><B>UNLIQ. BAL. OF<br />ADVANCES</B><br />(D)</td>
		</tr>
		<tr style='height:23pt;'>
			<td colspan="3" style='border-left:none;font-size:7pt;'>STAMP DATE:<br /><span style='font-weight:bold;'>
					<xsl:value-of select="/Submissions/Submission/StampDate" />
				</span></td>
			<td colspan="3" style='font-size:7pt;'>LAST UPDATED BY:<br /><span style='font-weight:bold;'>
					<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId" />
				</span></td>
			<td colspan="3" style='border-right:none;font-size:7pt;'>LAST UPDATED ON:<br /><span style='font-weight:bold;'>
					<xsl:value-of select="/Submissions/Submission/LastUpdateDate" />
				</span></td>
			<td colspan="3" style='text-align:center;border-top:none;font-weight:bold;font-size:7pt;'>CSFP ADMINISTRATION</td>
			<td colspan="4" style='text-align:right;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;font-size:7pt;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')" />
			</td>
			<td colspan="2" style='text-align:right;mso-number-format:"\@";vertical-align:middle;color:blue;font-weight:bold;font-size:7pt;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')" />
			</td>
			<td colspan="3" style='text-align:right;mso-number-format:"\@";vertical-align:middle;font-size:7pt;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')" />
			</td>
			<td colspan="3" style='text-align:right;mso-number-format:"\@";vertical-align:middle;border-right:none;color:blue;font-weight:bold;font-size:7pt;'>
				<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='4']/@Value,'#,##0','number')" />
			</td>
		</tr>
	</xsl:template>
	<xsl:template name="footer2">
		<xsl:param name="currRowNumber" />
		<tr style='mso-height-source:userset;height:9pt;'>
			<td colspan="18" style='border:none;border-top:2.0pt solid;'>FORM FNS-153 (6-95)</td>
			<td colspan="6" style='border:none;border-top:2.0pt solid;text-align:right;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime" /></td>
		</tr>
		<tr style='mso-height-source:userset;height:9pt;'>
			<td colspan="18" style='border:none;'>NDB Electronic Version</td>
			<td colspan="6" style='border:none;text-align:right;'>Page <xsl:value-of select="ceiling(($currRowNumber + 4 ) div 28)" /> of <xsl:value-of select="$totalPage" /></td>
		</tr>
		<tr style='height:12pt;'>
			<td colspan="24" style='border:none;'></td>
		</tr>
		<tr style='height:9pt;'>
			<td colspan="2" style='font-size:7pt;border:none;'><sup>1</sup>&#160; Food Gain/Loss Reason Code:</td>
			<td colspan="22" style='font-size:7pt;border:none;'> U - Unit for Human Consumption</td>
		</tr>
		<tr style='height:9pt;'>
			<td colspan="2" style='font-size:7pt;border:none;'></td>
			<td colspan="22" style='font-size:7pt;border:none;'> B - Bad or Damaged</td>
		</tr>
		<tr style='height:9pt;'>
			<td colspan="2" style='font-size:7pt;border:none;'></td>
			<td colspan="22" style='font-size:7pt;border:none;'> E - Reporting Error</td>
		</tr>
		<tr style='height:9pt;'>
			<td colspan="2" style='font-size:7pt;border:none;'></td>
			<td colspan="22" style='font-size:7pt;border:none;'> R - Returns</td>
		</tr>
		<tr style='height:9pt;'>
			<td colspan="2" style='font-size:7pt;border:none;'></td>
			<td colspan="22" style='font-size:7pt;border:none;'> O - Other</td>
		</tr>
	</xsl:template>
	<xsl:template name="printRow">
		<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowOrder = 2]">
			<xsl:if test="(position() - $page1Rows) mod $page2Rows = 1">
				<tr style='height:9pt;'>
					<td colspan="24" style="text-align:right;border:none;">FORM APPROVED OMB NO. 0548-0293</td>
				</tr>
				<xsl:call-template name="header2" />
				<xsl:call-template name="columnHeader" />
			</xsl:if>
			<tr>
				<td style='border-left:none;font-size:7pt;'>
					<xsl:value-of select="@Description1" />
				</td>
				<td style='font-size:7pt;'>
					<xsl:value-of select="@LookupId" />
				</td>
				<td style='font-size:7pt;'>
					<xsl:value-of select="@Description2" />
				</td>
				<td colspan="2" style='font-size:7pt;text-align:right;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='1']/@Value,'#,##0','number')" />
				</td>
				<td style='font-size:7pt;text-align:right;color:blue;font-weight:bold;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='2']/@Value,'#,##0','number')" />
				</td>
				<td style='font-size:7pt;text-align:right;color:blue;font-weight:bold;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='3']/@Value,'#,##0','number')" />
				</td>
				<td colspan="2" style='font-size:7pt;text-align:right;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='4']/@Value,'#,##0','number')" />
				</td>
				<td colspan="2" style='font-size:7pt;text-align:right;color:blue;font-weight:bold;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='5']/@Value,'#,##0','number')" />
				</td>
				<td style='font-size:7pt;text-align:right;color:blue;font-weight:bold;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='6']/@Value,'#,##0','number')" />
				</td>
				<td colspan="2" style='font-size:7pt;text-align:right;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='7']/@Value,'#,##0','number')" />
				</td>
				<td colspan="2" style='font-size:7pt;text-align:right;color:blue;font-weight:bold;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='8']/@Value,'#,##0','number')" />
				</td>
				<td style='font-size:7pt;text-align:right;mso-number-format:"\@";'>
			<xsl:if test="string-length(Column[@ColumnOrder='9']/@Value)!=0">
			<xsl:value-of select="format-number(Column[@ColumnOrder='9']/@Value,'#,##0','number')" />
			(<xsl:if test="string-length(Column[@ColumnOrder='10']/@Value)!=0">
				B:<xsl:value-of select="format-number(Column[@ColumnOrder='10']/@Value,'#,##0','number')" />
			</xsl:if>
			<xsl:if test="string-length(Column[@ColumnOrder='11']/@Value)!=0">
				U:<xsl:value-of select="format-number(Column[@ColumnOrder='11']/@Value,'#,##0','number')" />
			</xsl:if>
			<xsl:if test="string-length(Column[@ColumnOrder='22']/@Value)!=0">
				E:<xsl:value-of select="format-number(Column[@ColumnOrder='22']/@Value,'#,##0','number')" />
			</xsl:if>)
			</xsl:if>
				</td>
				<td style='font-size:7pt;text-align:right;color:blue;font-weight:bold;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='12']/@Value,'#,##0','number')" />
				</td>
				<td colspan="2" style='font-size:7pt;text-align:right;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='13']/@Value,'#,##0','number')" />
				</td>
				<td style='font-size:7pt;text-align:right;'>
					<xsl:if test="string-length(Column[@ColumnOrder='14']/@Value)!=0">
			<xsl:value-of select="format-number(Column[@ColumnOrder='14']/@Value,'#,##0','number')" />
			(<xsl:if test="string-length(Column[@ColumnOrder='15']/@Value)!=0">
				O:<xsl:value-of select="format-number(Column[@ColumnOrder='15']/@Value,'#,##0','number')" />
			</xsl:if>
			<xsl:if test="string-length(Column[@ColumnOrder='16']/@Value)!=0">
				E:<xsl:value-of select="format-number(Column[@ColumnOrder='16']/@Value,'#,##0','number')" />
			</xsl:if>
			<xsl:if test="string-length(Column[@ColumnOrder='17']/@Value)!=0">
				R:<xsl:value-of select="format-number(Column[@ColumnOrder='17']/@Value,'#,##0','number')" />
			</xsl:if>)
		</xsl:if>
				</td>
				<td colspan="2" style='font-size:7pt;text-align:right;'>
					<xsl:if test="string-length(Column[@ColumnOrder='18']/@Value)!=0">
			<xsl:value-of select="format-number(Column[@ColumnOrder='18']/@Value,'#,##0','number')" />
			(<xsl:if test="string-length(Column[@ColumnOrder='19']/@Value)!=0">
				O:<xsl:value-of select="format-number(Column[@ColumnOrder='19']/@Value,'#,##0','number')" />
			</xsl:if>
			<xsl:if test="string-length(Column[@ColumnOrder='20']/@Value)!=0">
				E:<xsl:value-of select="format-number(Column[@ColumnOrder='20']/@Value,'#,##0','number')" />
			</xsl:if>)
		</xsl:if>
				</td>
				<td style='font-size:7pt;color:blue;font-weight:bold;border-right:none;text-align:right;mso-number-format:"\@";'>
					<xsl:value-of select="format-number(Column[@ColumnOrder='21']/@Value,'#,##0','number')" />
				</td>
			</tr>
			<xsl:if test="position() = $page1Rows">
				<xsl:call-template name="footer2">
					<xsl:with-param name="currRowNumber" select="position()" />
				</xsl:call-template>
				<xsl:call-template name="pagebreak" />
			</xsl:if>
			<xsl:if test="(position() - $page1Rows) mod $page2Rows = 0 and position() > $page1Rows and position() &lt; count(/Submissions/Submission/SubmissionData/Row[@RowOrder=2])">
				<xsl:call-template name="footer2">
					<xsl:with-param name="currRowNumber" select="position()" />
				</xsl:call-template>
				<xsl:call-template name="pagebreak" />
			</xsl:if>
		</xsl:for-each>
	</xsl:template>
</xsl:stylesheet>
