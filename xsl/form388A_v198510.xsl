<?xml version="1.0" ?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" xmlns:msxsl="urn:schemas-microsoft-com:xslt" xmlns:xa="urn:schemas-microsoft-com:xml-analysis:mddataset" xmlns:ndb="ndb" xmlns:ms="urn:schemas-microsoft-com:xslt" xmlns:dt="urn:schemas-microsoft-com:datatypes" version="1.0">
	<xsl:output method='html' />
	<xsl:param name="workbook"/>
	<xsl:decimal-format name="number" decimal-separator='.' NaN="&#160;" grouping-separator=',' />
	<xsl:variable name="HtmlPage1Rows">22</xsl:variable>
	<xsl:variable name="HtmlPage2Rows">28</xsl:variable>
	<xsl:variable name="totalPage">
		<xsl:if test="count(Submissions/Submission/SubmissionData/Row) &gt; $HtmlPage1Rows">
			<xsl:value-of select="ceiling((count(Submissions/Submission/SubmissionData/Row) + $HtmlPage2Rows - $HtmlPage1Rows) div $HtmlPage2Rows)" />
		</xsl:if>
		<xsl:if test="count(Submissions/Submission/SubmissionData/Row) &lt;= $HtmlPage1Rows">1</xsl:if>
	</xsl:variable>
	<xsl:variable name="totalCount">
			<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row)" />
	</xsl:variable>
	<xsl:variable name="totalRow">
		<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row) + 2" />
	</xsl:variable>
	<xsl:variable name="col1Sum">
		<xsl:value-of select="Submissions/Submission/SubmissionData//Row[@RowOrder=2]/Column[@ColumnOrder=1]/@Value" />
	</xsl:variable>
	<xsl:variable name="col2Sum">
		<xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder=2]/Column[@ColumnOrder=2]/@Value" />
	</xsl:variable>
	<xsl:variable name="col3Sum">
		<xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder=2]/Column[@ColumnOrder=3]/@Value" />
	</xsl:variable>
	<xsl:variable name="col4Sum">
		<xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder=2]/Column[@ColumnOrder=4]/@Value" />
	</xsl:variable>
	<xsl:variable name="col5Sum">
		<xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder=2]/Column[@ColumnOrder=5]/@Value" />
	</xsl:variable>
	<xsl:variable name="col1col2Sum">
		<xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder=3]/Column[@ColumnOrder=2]/@Value" />
	</xsl:variable>
	<xsl:variable name="col3col4Sum">
		<xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder=3]/Column[@ColumnOrder=4]/@Value" />
	</xsl:variable>
	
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
		<xsl:value-of select="35 * $currPageNumber - 4" />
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
	<meta http-equiv="Content-Type" content="text/html; charset=windows-1252" />
	<meta name="ProgId" content="Excel.Sheet" />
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
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:712.2pt}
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
	border:0.5pt solid #c0c0c0;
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
				<table width="712.2pt">
					<col style="width:150pt" />
					<col style="width:25pt" />
					<col style="width:80pt" />
					<col style="width:80pt" />
					<col style="width:80pt" />
					<col style="width:80pt" />
					<col style="width:76pt" />
					<col style="width:38pt" />
					<col style="width:38pt" />
					<xsl:call-template name="header1" />
					<xsl:call-template name="columnHeader" />
					<xsl:call-template name="printRow" />
					<xsl:if test="$totalCount = 0">
					<tr>
						<td colspan="2" style='border-left:none;font-weight:bold;'></td>
						<td style='text-align:right;'></td>
						<td style='text-align:right;'></td>
						<td style='text-align:right;'></td>
						<td style='text-align:right;'></td>
						<td colspan="3" style='text-align:right;border-right:none;'></td>
					</tr>
						<xsl:call-template name="footer1" />
						<xsl:call-template name="footer2">
							<xsl:with-param name="currRowNumber" select="1" />
						</xsl:call-template>
					</xsl:if>
					
				</table>
			</body>
		</html>
</xsl:template>

<xsl:template name="pagebreak">
		<PageBreaks />
		<tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'>
			<td colspan="9" style='border:none;'></td>
		</tr>
</xsl:template>

<xsl:template name="printTotal">
	<tr>
		<td colspan="2" style='border-left:none;font-weight:bold;'>STATE TOTAL</td>
		<td style='text-align:right;'>
			<xsl:value-of select="format-number(number($col1Sum),'#,###','number')" />
		</td>
		<td style='text-align:right;'>
			<xsl:value-of select="format-number(number($col2Sum),'#,###','number')" />
		</td>
		<td style='text-align:right;'>
			<xsl:value-of select="format-number(number($col3Sum),'#,###','number')" />
		</td>
		<td style='text-align:right;'>
			<xsl:value-of select="format-number(number($col4Sum),'#,###','number')" />
		</td>
		<td colspan="3" style='text-align:right;border-right:none;'>
			<xsl:value-of select="format-number(number($col5Sum),'#,###','number')" />
		</td>
	</tr>
	<tr>
		<td colspan="2" style='border-left:none;font-weight:bold;'>TOTAL OF PA &#38; NPA</td>
		<td colspan="2" style='text-align:right;'>
			<xsl:value-of select="format-number($col1col2Sum,'#,###','number')" />
		</td>
		<td colspan="2" style='text-align:right;'>
			<xsl:value-of select="format-number($col3col4Sum,'#,###','number')" />
		</td>
		<td colspan="3" style='border-right:none;text-align:right;'>&#160;</td>
	</tr>
</xsl:template>

<xsl:template name="header1">
		<tr>
			<td colspan="9" style='text-align:center;vertical-align:middle;font-weight:bold;font-size:10pt;border:none;border-top:2pt solid;border-bottom:1.2pt solid;height:28.0pt'>
		FOOD STAMP PROGRAM PROJECT AREA DATA FORMAT</td>
		</tr>
		<tr style='height:35.0pt'>
			<td colspan="6" rowspan="2" style='vertical-align:middle;border-left:none;font-size:9pt;'>This suggested format is provided to ensure consistent 
      reporting nationwide. The actual participation and issuance data reported 
      shall be figures calculated from the annual or automated issuance documents 
      from which households received their allotments.</td>
			<td colspan="3" style='border-right:none;'>2. REPORT MONTH &amp; YEAR (FNS-388 Report Attachment) 
			<span style='font-weight:bold;'>
			<xsl:if test="/Submissions/Submission/Time/@Level = 'Year'" >
				<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
			</xsl:if>
			<xsl:if test="/Submissions/Submission/Time/@Level != 'Year'" >
				<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@Description"/>
			</xsl:if>
			<xsl:if test="string-length(/Submissions/Submission/Program/@ProgramId) &gt; 0" >, <xsl:value-of select="substring(/Submissions/Submission/Program/@ProgramId, 5, 5)"/>
  			</xsl:if>
  			<xsl:if test="string-length(/Submissions/Submission/Revision) &gt; 0" >, Revision <xsl:value-of select="/Submissions/Submission/Revision"/>
  			</xsl:if>
			</span></td>
		</tr>
		<tr style='height:15pt'>
			<td colspan="3" style='border-right:none;'>AGENCY CODE: <span style='font-weight:bold;'>
			<xsl:if test="/Submissions/Submission/Geographic/@Level='Agency'" >
				<xsl:value-of select="/Submissions/Submission/Geographic/Agency/@AgencyId"/>
			</xsl:if>
			<xsl:if test="/Submissions/Submission/Geographic/@Level != 'Agency'" >
				<xsl:value-of select="/Submissions/Submission/Geographic//@Name"/>
			</xsl:if>
			</span></td>
		</tr>
</xsl:template>
	
<xsl:template name="header2">
		<tr style='height:8pt;'>
			<td colspan="9" style="text-align:right;border:none;border-bottom:2pt solid;font-size:6pt;">&#160;</td>
		</tr>
</xsl:template>
	
<xsl:template name="columnHeader">
		<tr>
			<td rowspan="3" colspan="2" style='text-align:center;vertical-align:middle;border-left:none;'>3. PROJECT AREA<br />CODE &amp; NAME</td>
			<td colspan="4" style='text-align:center;vertical-align:middle;font-size:9pt'>PARTICIPATION</td>
			<td rowspan="3" colspan="3" style='text-align:center;vertical-align:middle;border-right:none;'>6. TOTAL ACTUAL <br />COUPON ISSUANCE</td>
		</tr>
		<tr>
			<td colspan="2" style='text-align:center;vertical-align:middle'>4. NUMBER OF PERSONS</td>
			<td colspan="2" style='text-align:center;vertical-align:middle'>5. NUMBER OF HOUSEHOLDS</td>
		</tr>
		<tr style='height:24pt'>
			<td style='text-align:center;vertical-align:middle'>PUBLIC<br />ASSISTANCE</td>
			<td style='text-align:center;vertical-align:middle'>NON-PUBLIC<br />ASSISTANCE</td>
			<td style='text-align:center;vertical-align:middle'>PUBLIC<br />ASSISTANCE</td>
			<td style='text-align:center;vertical-align:middle'>NON-PUBLIC<br />ASSISTANCE</td>
		</tr>
</xsl:template>

<xsl:template name="printRow">
		<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
			<xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 1">
				<xsl:call-template name="header2" />
				<xsl:call-template name="columnHeader" />
			</xsl:if>
			<tr>
				<td colspan="2" style='vertical-align:middle;border-left:none;text-align:left;font-size:7pt;'><xsl:value-of select="@LookupId" />&#160;<xsl:value-of select="@Description1" /></td>
				<td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
					<xsl:value-of select="format-number(Column[@ColumnOrder=1]/@Value,'#,###','number')" />
				</td>
				<td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
					<xsl:value-of select="format-number(Column[@ColumnOrder=2]/@Value,'#,###','number')" />
				</td>
				<td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
					<xsl:value-of select="format-number(Column[@ColumnOrder=3]/@Value,'#,###','number')" />
				</td>
				<td style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
					<xsl:value-of select="format-number(Column[@ColumnOrder=4]/@Value,'#,###','number')" />
				</td>
				<td colspan="3" style='vertical-align:middle;border-right:none;text-align:right;color:blue;font-weight:bold;'>
					<xsl:value-of select="format-number(Column[@ColumnOrder=5]/@Value,'#,###','number')" />
				</td>
			</tr>
			<xsl:if test="(position() = $totalCount) or (position() = count(/Submissions/Submission/SubmissionData/Row[@RowNumber=1]))">
				<xsl:call-template name="printTotal" />
				<xsl:if test="$totalCount &lt;= $HtmlPage1Rows">
					<xsl:call-template name="footer1" />
					<xsl:call-template name="footer2">
						<xsl:with-param name="currRowNumber" select="position()" />
					</xsl:call-template>
				</xsl:if>
				<xsl:if test="$totalCount &gt; $HtmlPage1Rows">
					<xsl:call-template name="footer2">
						<xsl:with-param name="currRowNumber" select="position()" />
					</xsl:call-template>
				</xsl:if>
			</xsl:if>
			<xsl:if test="position() = $HtmlPage1Rows and $totalRow &gt; $HtmlPage1Rows and position() != $totalCount">
				<xsl:call-template name="footer1" />
				<xsl:call-template name="footer2">
					<xsl:with-param name="currRowNumber" select="position()" />
				</xsl:call-template>
				<xsl:call-template name="pagebreak" />
			</xsl:if>
			<xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 0 and position() > $HtmlPage1Rows and position() != $totalCount">
				<xsl:call-template name="footer2">
					<xsl:with-param name="currRowNumber" select="position()" />
				</xsl:call-template>
				<xsl:call-template name="pagebreak" />
			</xsl:if>
		</xsl:for-each>
</xsl:template>

<xsl:template name="footer1">
		<tr align="LEFT" valign="TOP" style='height:30.0pt'>
			<td colspan="2" style='border-left:none;border-bottom:2pt solid;'>NAME OF AUTHORIZED OFFICIAL</td>
			<td colspan="2" style='border-bottom:2pt solid;'>TITLE OF AUTHORIZED OFFICIAL</td>
			<td colspan="1" style='border-bottom:2pt solid;'>STAMP DATE<span style='font-weight:bold;'>
				<br/><xsl:value-of select="/Submissions/Submission/StampDate"/></span></td>
			<td colspan="1" style='border-bottom:2pt solid;'>SIGN DATE<span style='font-weight:bold;'>
				<br/><xsl:value-of select="/Submissions/Submission/SignDate"/></span></td>
			<td colspan="1" style='border-bottom:2pt solid;'>LAST UPDATED BY<span style='font-weight:bold;'>
				<br/><xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId" /></span>
			</td>
			<td colspan="2" style='border-right:none;border-bottom:2pt solid;'>LAST UPDATED ON<span style='font-weight:bold;'>
				<br/><xsl:value-of select="/Submissions/Submission/LastUpdateDate"/></span>
			</td>
		</tr>
</xsl:template>

<xsl:template name="footer2">
		<xsl:param name="currRowNumber" />
		<xsl:variable name="currPage">
			<xsl:if test="$totalCount &lt;= $HtmlPage1Rows"><xsl:value-of select="1" /></xsl:if>
			<xsl:if test="$totalCount &gt; $HtmlPage1Rows"><xsl:value-of select="ceiling(($currRowNumber - $HtmlPage1Rows) div $HtmlPage2Rows) + 1" /></xsl:if>
		</xsl:variable>
		<tr style='height:9pt'>
			<td colspan="6" style='border:none;font-size:7pt;padding:0pt;border-top:2pt solid;'>FNS-388A (10-85)</td>
			<td colspan="3" style='border:none;text-align:right;font-size:7pt;padding:0pt;border-top:2pt solid;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime" /></td>
		</tr>
		<tr style='height:9pt'>
			<td colspan="6" style='border:none;font-size:7pt;padding:0pt'>NDB Electronic Version</td>
			<td colspan="3" style='border:none;text-align:right;font-size:7pt;padding:0pt'>Page <xsl:value-of select="$currPage"/> of <xsl:value-of select="$totalPage" /> </td>
		</tr>
</xsl:template>

</xsl:stylesheet>
