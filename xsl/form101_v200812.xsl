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
<xsl:variable name="HtmlPage1Rows">14</xsl:variable>
<xsl:variable name="HtmlPage2Rows">31</xsl:variable>
<xsl:variable name="HtmlPage1HeaderRows">19</xsl:variable>
<xsl:variable name="HtmlPage2HeaderRows">8</xsl:variable>
<xsl:variable name="totalRow">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row)" />
</xsl:variable>
<xsl:variable name="totalPage">
	<xsl:choose>
	<xsl:when test="$totalRow &gt; $HtmlPage1Rows">
		<xsl:value-of select="ceiling(($totalRow - $HtmlPage1Rows) div $HtmlPage2Rows) +1" />
	</xsl:when>	
	<xsl:otherwise>
		<xsl:value-of select="1" />
	</xsl:otherwise>
	</xsl:choose>
</xsl:variable>

<xsl:variable name="col1Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=1]/@Value)" />
</xsl:variable>
<xsl:variable name="col2Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=2]/@Value)" />
</xsl:variable>
<xsl:variable name="col3Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=3]/@Value)" />
</xsl:variable>
<xsl:variable name="col4Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=4]/@Value)" />
</xsl:variable>
<xsl:variable name="col5Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=5]/@Value)" />
</xsl:variable>
<xsl:variable name="col6Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=6]/@Value)" />
</xsl:variable>
<xsl:variable name="col7Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=7]/@Value)" />
</xsl:variable>
<xsl:variable name="col8Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=8]/@Value)" />
</xsl:variable>
<xsl:variable name="col9Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=9]/@Value)" />
</xsl:variable>
<xsl:variable name="col10Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=10]/@Value)" />
</xsl:variable>
<xsl:variable name="col11Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=11]/@Value)" />
</xsl:variable>
<xsl:variable name="col12Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=12]/@Value)" />
</xsl:variable>
<xsl:variable name="col13Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=13]/@Value)" />
</xsl:variable>
<xsl:variable name="col14Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=14]/@Value)" />
</xsl:variable>
<xsl:variable name="col15Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=15]/@Value)" />
</xsl:variable>
<xsl:variable name="col16Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=16]/@Value)" />
</xsl:variable>
<xsl:variable name="col17Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=17]/@Value)" />
</xsl:variable>
<xsl:variable name="col18Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=18]/@Value)" />
</xsl:variable>
<xsl:variable name="col19Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=19]/@Value)" />
</xsl:variable>
<xsl:variable name="col20Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=20]/@Value)" />
</xsl:variable>
<xsl:variable name="col21Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=21]/@Value)" />
</xsl:variable>
<xsl:variable name="col22Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=22]/@Value)" />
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
	<xsl:choose>
	<xsl:when test="$currPageNumber = 1">
		<xsl:value-of select="$HtmlPage1Rows + $HtmlPage1HeaderRows" />
	</xsl:when>	
	<xsl:otherwise>
		<xsl:value-of select="($HtmlPage2Rows + $HtmlPage2HeaderRows) * ($currPageNumber - 1) + $HtmlPage1Rows + $HtmlPage1HeaderRows" />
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


<xsl:template match='/'>

<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head>
	<meta http-equiv="Content-Type" content="text/html; charset=UTF-8"/>
	<meta name="ProgId" content="Excel.Sheet"/>
	<xsl:text disable-output-escaping="yes">
&lt;style>
&lt;!--
@page
	{mso-header-data:&amp;RPage &amp;P of &amp;N;
	margin:.5in 0.5in .5in 0.5in;
	mso-horizontal-page-align:center;
	mso-header-margin:1.0in;
	mso-footer-margin:0in;
	mso-page-orientation:landscape;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:611.1pt}
tr
	{mso-height-source:userset;
	height:14.2pt}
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
	mso-number-format:General;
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
        &lt;x:Scale>95&lt;/x:Scale>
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
        &lt;x:Scale>95&lt;/x:Scale>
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
<table cellspacing="0" width="1352.6pt">
<col style="mso-width-source:userset;width:142.6pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>
<col style="mso-width-source:userset;width:55.00pt"/>

   <xsl:choose>
     <!--///CER3646; Changed By: EWu; Purpose: Restructure About FPRS Page;rollback-->
     <!--///CR4208; Changed By: EWu; Purpose: SNAP 101 Excel style sheet; List of other components affected: None-->
     <xsl:when test= "/Submissions/Submission/Program/@MainProgram !='SNAP'">
			<xsl:call-template name="Header" />
		</xsl:when>
		<xsl:otherwise >
	        <xsl:call-template name="Headerfsp" />
	    </xsl:otherwise>
    </xsl:choose>
  

 <xsl:choose>
   <!--///CER3646; Changed By: EWu; Purpose: Restructure About FPRS Page;rollback-->
   <!--///CR4208; Changed By: EWu; Purpose: SNAP 101 Excel style sheet; List of other components affected: None-->
   <xsl:when test= "/Submissions/Submission/Program/@MainProgram !='SNAP'">
			<xsl:call-template name="columnHeader" />
		</xsl:when>
		<xsl:otherwise >
	        <xsl:call-template name="columnHeaderfsp" />
	        		<tr>
							<td colspan="1" style='border-left:none;font-weight:bold;'>SA Totals</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col1Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col2Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col3Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col4Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col5Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col6Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col7Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col8Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col9Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col10Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col11Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col12Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col13Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col14Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col15Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col16Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col17Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col18Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col19Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col20Sum),'#,##0','number')" />
							</td>
							<td style='text-align:right;'>
								<xsl:value-of select="format-number(number($col21Sum),'#,##0','number')" />
							</td>
							<td colspan="1" style='text-align:right;'>
								<xsl:value-of select="format-number(number($col22Sum),'#,##0','number')" />
							</td>
						</tr>
	        <xsl:call-template name="printRowfsp" />
		</xsl:otherwise>
    </xsl:choose>
<!--<xsl:call-template name="columnHeader" />-->

    
</table>

</body>
</html>

</xsl:template>


<xsl:template name="PrintRow">
<xsl:param name="currRowNumber"/>
	<xsl:choose>
	<xsl:when test="$currRowNumber !='16'">
	<td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
	
    </xsl:when>
    <xsl:otherwise>
    <td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
	<td colspan="2">
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
	    </xsl:otherwise>
    </xsl:choose>
   </xsl:template>
   
    <xsl:template name="printRowfsp">
		<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
			<xsl:variable name="currPageNumber">
				<xsl:choose>
				<xsl:when test="position() &gt; $HtmlPage1Rows">
					<xsl:value-of select="ceiling((position() - $HtmlPage1Rows) div $HtmlPage2Rows) + 1" />
				</xsl:when>	
				<xsl:otherwise>
					<xsl:value-of select="1" />
				</xsl:otherwise>
				</xsl:choose>
			</xsl:variable>

			<xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 1">
				<xsl:call-template name="columnHeaderfsp" />		
			</xsl:if>
					
						
			<tr style='mso-height-source:userset;height:12.0pt;'>
				<td colspan="1" style='border-left:none;'>
				<xsl:value-of select="@LookupId" />&#160;<xsl:value-of select="@Description1" /></td>
				<td colspan="1" style='text-align:right;vertical-align:middle;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=1]/@Value,'#,##0','number')" />
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=2]/@Value,'#,##0','number')" />
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=3]/@Value,'#,##0','number')" />
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=4]/@Value,'#,##0','number')" />
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=5]/@Value,'#,##0','number')" />
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=6]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=7]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=8]/@Value,'#,##0','number')" />				
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=9]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=10]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=11]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=12]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=13]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=14]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=15]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=16]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=17]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=18]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=19]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=20]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;border-right:none;'>
					<xsl:value-of select="format-number(Column[@ColumnOrder=21]/@Value,'#,##0','number')" />					
				</td>
				<td colspan="1" style='text-align:right;vertical-align:middle;font-weight:bold;'>
					<xsl:attribute name="style">
					<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
					</xsl:attribute>
					<xsl:value-of select="format-number(Column[@ColumnOrder=22]/@Value,'#,##0','number')" />				
				</td>
			</tr>
				
			<xsl:if test="position() = $HtmlPage1Rows ">
				<xsl:call-template name="footer1" />
				<xsl:call-template name="footer2">
					<xsl:with-param name="currPageNumber" select="$currPageNumber" />
				</xsl:call-template>
				<xsl:call-template name="pagebreak"/>
			</xsl:if>
			<xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 0 and position() > $HtmlPage1Rows">
				<xsl:call-template name="footer2">
					<xsl:with-param name="currPageNumber" select="$currPageNumber" />
				</xsl:call-template>
				<xsl:call-template name="pagebreak"/>
			</xsl:if>
			<xsl:if test="(position()  = $totalRow)">
				<xsl:choose>
					<xsl:when test="$totalRow &lt; $HtmlPage1Rows">
						<xsl:call-template name="footer1" />
						<xsl:call-template name="footer2">
							<xsl:with-param name="currPageNumber" select="$currPageNumber" />
							</xsl:call-template>					
					</xsl:when>	
					<xsl:otherwise>
							<xsl:call-template name="footer2">
								<xsl:with-param name="currPageNumber" select="$currPageNumber" />
							</xsl:call-template>
					</xsl:otherwise>
				</xsl:choose>
			</xsl:if>
      </xsl:for-each>
      
      <xsl:if test="$totalRow = 0">
        <xsl:variable name="currPageNumber"></xsl:variable>
        <xsl:call-template name="footer1" />
        <xsl:call-template name="footer2">          
            <xsl:with-param name="currPageNumber" select="1" />
        </xsl:call-template>
      </xsl:if>
</xsl:template>


<xsl:template name="pagebreak">
		<PageBreaks />
		<tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'>
			<td colspan="24" style='border-bottom:none;border-top:none'></td>
		</tr>
</xsl:template>

<xsl:template name="columnHeader">
	<tr style='mso-height-source:userset;height:38.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		<div align="left">&#160;HOUSEHOLD CONTACTS WHO MARKED <u>ONLY ONE</u> RACE</div>
	</td>
	<td colspan="2" style='font-size:7.0pt;text-align:center;vertical-align:middle;'> 
		(A)&#160;TOTAL NUMBER OF HOUSEHOLD CONTACTS BY RACE 
	</td>
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;'> 
    <div align="center">(B)&#160;NUMBER OF HISPANIC OR LATINO HOUSEHOLD CONTACTS
     REPORTED IN COLUMN A BY RACE</div>
	</td>   
</tr>  			 
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;6. American Indian or Alaska Native
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'6'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;7. Asian
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'7'"/>
	</xsl:call-template>
</tr>  
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;8. Black or African American
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'8'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-right:none;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;9. Native Hawaiian or Other Pacific Islander
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'9'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-right:none;border-left:none;vertical-align:middle;'> 
		<div align="left">&#160;&#160;&#160;&#160;&#160;&#160;10. White</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'10'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		<div align="left">&#160;HOUSEHOLD CONTACTS WHO MARKED <u>TWO RACES</u></div>
	</td>
	<td colspan="2" style='font-size:7.0pt;text-align:center;vertical-align:middle;'> 
		
	</td>
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;'> 
    
	</td>   
</tr>  			 
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;11. American Indian or Alaska Native and White
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'11'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;12. Asian and White
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'12'"/>
	</xsl:call-template>
</tr>  
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;13. Black or African American and White
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'13'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:26.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-right:none;border-left:none;vertical-align:middle;'> 
		&#160;&#160;&#160;&#160;&#160;&#160;14. American Indian or Alaska Native and Black or
		<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;African American
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'14'"/>
	</xsl:call-template>
</tr>  	
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-right:none;border-left:none;vertical-align:middle;'> 
		<div align="left">&#160;&#160;&#160;&#160;&#160;&#160;15. Balance Reporting More Than One Race</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'15'"/>
	</xsl:call-template>
</tr> 
<tr style='mso-height-source:userset;height:16.1pt;'>
	<td colspan="4" style='font-size:9.0pt;border-right:none;border-left:none;vertical-align:middle;'> 
		<div align="left">&#160;&#160;&#160;&#160;&#160;&#160;16. Total (Add Items 6 thru 15)</div>
	</td>
	<xsl:call-template name="PrintRow">
	<xsl:with-param name="currRowNumber" select="'16'"/>
	</xsl:call-template>
</tr>
<tr style='mso-height-source:userset;height:40.0pt;'> 
    <td colspan="8" style='font-size:7.0pt;border-right:none;border-left:none;'> 
      17. REMARKS <br/><xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td> 
  </tr>     

<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="2"  style='font-size:9.0pt;border-left:none'> 
		DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:9.0pt'> 
		TITLE
	</td>
	<td colspan="3" style='font-size:9.0pt;border-right:none'> 
		SIGNATURE
	</td>
</tr>    	
<tr style='mso-height-source:userset;height:25.2pt;'>
	<td colspan="2" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none'> 
		STAMP/CERTIFY DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none;font-size:8.0pt'> 
		LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	</span>
	</td>
	<td colspan="3" style='font-size:9.0pt;border-right:none;border-bottom:2.0pt solid;'> 
		LAST UPDATED ON
		<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
	</td>
</tr>    		
<tr style='mso-height-source:userset;height:12.0pt;'>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'>
    <div align="left">
      <xsl:choose>
        <xsl:when test= "/Submissions/Submission/Time/ForCYMonth/@FiscalYear >= 2009">
          <xsl:text >FORM FNS-101 (12-08) Previous editions are obsolete.</xsl:text>
        </xsl:when>
        <xsl:otherwise >
          <xsl:text >FORM FNS-101 (10-06) Previous editions are obsolete.</xsl:text>
        </xsl:otherwise>
      </xsl:choose>
    </div>
   <!-- <div align="left">FORM FNS-101 (10-06) Previous editions are obsolete.</div> -->
	</td>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="right"> </div>
	</td>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
		<div align="right">
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		</div>
	</td>
</tr>  	
<tr style='mso-height-source:userset;height:8.8pt;'>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="left">NDB Electronic Version</div>
	</td>
	<td colspan="2" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="right"> </div>
	</td>
	<td colspan="3" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
		<div align="right">Page 1 of 1</div>
	</td>
</tr>  	
</xsl:template>

<xsl:template name="footer1">
<!--  <tr style='mso-height-source:userset;height:28.0pt;'> 
    <td colspan="11" style='border-left:none;border-right:none;font-style:italic;'>
     NOTE:&#160;&#160;&#160; Total number of participating households should agree with the date reported on the respective monthly
     report (July) submitted for the Food Stamp Program (Form FNS-388A) or the Food Distribution Program on Indian Reservations
      (Form FNS-152).    
    </td>
  </tr> -->
  
  <tr style='mso-height-source:userset;height:54.0pt;'> 
    <td colspan="11" style='border-left:none;'>
     17. REMARKS<br/>
		<xsl:choose>
			<xsl:when test="contains(normalize-space(/Submissions/Submission/Remarks), '~')">
				<xsl:if test="substring-before(normalize-space(/Submissions/Submission/Remarks),'~') != '' and substring-after(normalize-space(/Submissions/Submission/Remarks), '~')!= ''">
					<xsl:value-of select = "substring-before(normalize-space(/Submissions/Submission/Remarks), '~')"/>
					<br/>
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

  <tr style='mso-height-source:userset;height:28.0pt;'> 
    <td colspan="1" style='border-left:none;'>DATE<br/>
    <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span> </td>
    <td colspan="4" style=''>TITLE</td>
    <td colspan="18" style='border-right:none;'>SIGNATURE</td>
  </tr>
 
  <tr style='mso-height-source:userset;height:28.3pt;'> 
    <td colspan="1" style='border-left:none;border-bottom: 2pt solid;'>STAMP/CERTIFY DATE<br/>
		<span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>    
   </td>
    <td colspan="4" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="18" style='border-right:none;'>LAST UPDATED ON
    	<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
    </td>
  </tr>
</xsl:template>


   <xsl:template name="columnHeaderfsp">
   <tr style='mso-height-source:userset;border-bottom:none;height:24.0pt;'>
	<td colspan="1" style='border-left:none;'></td>
	<td colspan="5" style='border-left:none;border-bottom:none;border-right:none;'><u>COLUMN A</u>: TOTAL NUMBER OF HOUSEHOLD CONTACTS BY RACE
	</td>
	<td colspan="5" style='border-left:none;border-bottom:none;border-right:none;'><u>COLUMN B</u>: NUMBER OF HISPANIC OR LATINO HOUSEHOLD CONTACTS REPORTED IN COLUMN A BY RACE
	</td>
	</tr>
	
	  <tr style='mso-height-source:userset;height:24.0pt;'> 
    <td colspan="1" style='border-left:none;border-bottom:none;border-top:none'></td>
    <td colspan="10" style='border-left:none;border-bottom:none;vertical-align:middle;'>
    <div align = "center">HOUSEHOLD CONTACTS WHO MARKED <u>ONLY ONE</u> RACE </div>
    </td>
    <td colspan="8" style='border-left:none;border-bottom:none;vertical-align:middle;'>
    <div align = "center">HOUSEHOLD CONTACTS WHO MARKED <u>TWO RACES</u> </div>
    </td>
      
    <td colspan="4" style='border-left:none;border-bottom:none;'></td>
    </tr>
	<tr style='mso-height-source:userset;height:0.1pt;'>
		<td colspan="8" style='border-bottom:none;border-top:none'></td>
	</tr>
	
	<tr style='mso-height-source:userset;height:34.0pt;'>
	<td colspan="1" rowspan = "2" style='vertical-align:top;text-align:left;border-left:none;border-bottom:none;border-top:none;mso-pattern:auto none'>PARTICIPATION IN FOOD PROGRAMS <br/>BY RACE</td>
	<td colspan = "2">6. American Indian or Alaska Native</td>
	<td colspan = "2">7. Asian</td>
	<td colspan = "2">8. Black or African American</td>
	<td colspan = "2">9. Native Hawaiian or other Pacific Islander</td>
	<td colspan = "2">10. White</td>	
	<td colspan = "2">11. American Indian or Alaska Native and White</td>
	<td colspan = "2">12. Asian and White</td>
	<td colspan = "2">13. Black or African American and White</td>
	<td colspan = "2">14. American Indian or Alaska Native and Black or African American</td>
	<td colspan = "2">15. Balance Reporting more than one race</td>
	<td colspan = "2">16. Total (Add items 6 thru 15)</td>
</tr>
	
<tr style='mso-height-source:userset;height:15.0pt;'> 
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
	</td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
    <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN A
    </td>
     <td colspan="1" style='text-align:right;border-bottom:none;vertical-align:middle;'>
		COLUMN B
    </td>
   </tr>
</xsl:template>



<xsl:template name="Headerfsp">
    <tr style='mso-height-source:userset;height:18pt;font-weight:bold;'>
      <td colspan="11" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'>
        <div align="right">
        </div>
      </td>
      <td colspan="12" style='border-top:none;border-left:none;border-right:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:23.25pt;'>
      <td colspan="11" style='border-left:none;border-right:none;border-bottom:none;border-top: 2pt solid;vertical-align:bottom;'>
        <div align="center">U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE</div>
      </td>
      <td colspan="12" style='border-left:none;border-right:none;border-bottom:none;border-top: 2pt solid;vertical-align:bottom;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'>
      <td colspan="11" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">PARTICIPATION IN FOOD PROGRAMS - BY RACE</div>
      </td>
    </tr>

    <!--<tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'>
      <td colspan="11" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>

      </td>
    </tr>-->

    <tr style='mso-height-source:userset;height:23.25pt;'>
      <td colspan="11" style='border-left:none;border-right:none;border-top:none;border-bottom: 1.2pt solid;vertical-align:bottom;'>
        <div align="center">FNS Instruction 113-1</div>
      </td>
      <td colspan="12" style='border-left:none;border-right:none;border-top:none;border-bottom: 1.2pt solid;vertical-align:bottom;'>
        
      </td>
    </tr>



    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="1" style='border-left:none;border-bottom:none'>1. STATE/ITO:</td>
      <td colspan="2" style='border-bottom:none'> 2. PROGRAM: ("X" one only)</td>
      <td colspan="3" style='border-bottom:none'>3A. NAME OF PROJECT AREA: </td>
      <td colspan="5" style='border-bottom:none;border-right:none;'>3B. PROJECT AREA CODE: </td>
      
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="1" rowspan = "2" style='border-left:none;border-top:none;text-align:left;vertical-align:middle;font-weight:bold;'>

        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
        <xsl:value-of select="/Submissions/Submission/DistributionAgency/@DistributionAgencyId"/>
      </td>
      <td colspan ="2" style='border-top:none;border-bottom:none'>

        <span style='font-weight:bold;'>
          &#160;&#160;&#160;&#160;<u> X </u>
        </span>
        &#160;&#160;SNAP

      </td>
      <td colspan="3"  style='border-top:none;border-bottom:none;vertical-align:middle;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
      </td>
      <td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>

      </td>
      
    </tr>

    <tr style='mso-height-source:userset;height:16.0pt;'>

      <td colspan="2" style='border-top:none;'>
        <span style='font-weight:bold;'>
          &#160;&#160;&#160;&#160;__&#160;&#160;
        </span>
        FDPIR
      </td>
      <td colspan="3" style='border-top:none;'></td>
      <td colspan="5" style='border-top:none;border-right:none;'></td>
    </tr>


    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="5" style='border-top:none;border-left:none;border-bottom:none'>
        4. NAME &amp; ADDRESS OF REPORTING AGENCY:

      </td>
      <td colspan="6"  style='border-top:none;border-right:none;border-bottom:none'>
        5. REPORTING YEAR:

      </td>
      <td colspan="12" style='border-left:none;border-right:none;border-bottom:none'></td>
    </tr>

    <tr style='mso-height-source:userset;height:50.0pt;'>
      <td colspan="5" style='border-top:none;border-left:none;' >
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/><br/>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
        <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
          &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/><br/>
        </xsl:if>
        <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
          &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
        </xsl:if>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/> &#160;
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/> - 
        <!--<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
          , <xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip,1,7)"/>
        </xsl:if>-->
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
      </td>
      <td colspan="6"  style='border-top:none;border-right:none;'>
        &#160;&#160;&#160;&#160;July&#160;
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
        </span>, Revision&#160;<span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/Revision"/>
        </span>
      </td>
      <td colspan="12" style='border-left:none;border-right:none;border-top:none'></td>
    </tr>


</xsl:template>

<xsl:template name="Header">
   <tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
    <td colspan="8" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right"></div>
    </td>
  </tr>
 
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="8" style='border-left:none;border-right:none;border-bottom:none;border-top: 2pt solid;'> 
      <div align="center">U.S. DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
    </td>
  </tr>
 
  <tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'> 
    <td colspan="8" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'> 
      <div align="center">PARTICIPATION IN FOOD PROGRAMS - BY RACE</div>
    </td>
  </tr>
 
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="8" style='border-left:none;border-right:none;border-top:none;border-bottom: 1.2pt solid;'> 
      <div align="center">FNS Instruction 113-1</div>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:50.0pt;'> 
    <td colspan="8" style='border-left:none;border-right:none;'> 
      Public reporting burden for this collection of information is estimated to average 2 hours per response,
      including the time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and completing and 
      reviewing the collection of information. Send comments regarding this burden estimate or 
      any other aspect of this collection of information including suggestions for reducing this burden, to Department 
      of Agriculture, Clearance Office, OIRM, P.O. Box 7630, Washington, D.C. 20250
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="1" style='border-left:none;border-bottom:none'>1. STATE</td>
    <td colspan="2" style='border-bottom:none'> 2. PROGRAM ("X" one only.</td>
    <td colspan="2" style='border-bottom:none'>3. NAME OF PROJECT  </td>
    <td colspan="3" style='border-bottom:none;border-right:none;'>4. NAME &amp; ADDRESS OF REPORTING WELFARE AGENCY</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="1" rowspan = "2" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:middle;font-weight:bold;'>
    &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>&#160;<xsl:value-of select="/Submissions/Submission/DistributionAgency/@DistributionAgencyId"/>
    </td>
    <td colspan="2" style='border-top:none;border-bottom:none'>&#160;&#160;&#160;&#160;Use separate form for</td>
    <td colspan="2" style='border-top:none;border-bottom:none'>&#160;&#160;&#160;&#160;AREA AND PROJECT</td>
    <td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'>&#160;&#160;&#160;&#160;OR DISTRIBUTING AGENCY</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="2" style='border-top:none;border-bottom:none'> &#160;&#160;&#160;&#160;each program).</td>
    <td colspan="2" style='border-top:none;border-bottom:none'> &#160;&#160;&#160;&#160;AREA CODE</td>
    <td colspan="3" rowspan = "3" style='border-top:none;border-right:none;vertical-align:middle;font-weight:bold; font-size:7pt;'>
    		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/><br/>
    		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/><br/>
		</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
		</xsl:if>
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/> &#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/> 
		<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
		, <xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip,1,7)"/> 
		</xsl:if>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:16.0pt;'> 
    <td colspan="1" style='border-left:none;border-bottom:none'>5. REPORTING YEAR</td>
    <td colspan="2" style='border-top:none;border-bottom:none'> &#160;&#160;
    <span style='text-decoration:underline;font-weight:bold;'>
    <xsl:choose>
      <!--///CER3646; Changed By: EWu; Purpose: Restructure About FPRS Page;rollback-->
      <!--///CR4208; Changed By: EWu; Purpose: SNAP 101 Excel style sheet; List of other components affected: None-->
      <xsl:when test= "/Submissions/Submission/Program/@MainProgram='SNAP'">
			<xsl:text >&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>
    </span>
      <xsl:choose>
      <xsl:when test= "/Submissions/Submission/Time/ForCYMonth/@FiscalYear >= 2009">
        <xsl:text >&#160;&#160;&#160; SNAP</xsl:text>
      </xsl:when>
        <xsl:otherwise >
          <xsl:text >&#160;&#160;&#160;Food Stamp</xsl:text>
        </xsl:otherwise>
      </xsl:choose>
        </td>
   <!-- &#160;&#160;&#160;Food Stamp </td> -->
    <td colspan="2" rowspan = "2" style='border-top:none;vertical-align:middle;font-weight:bold;'>
    &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:16.0pt;'> 
    <td colspan="1" style='border-top:none;border-left:none;'>&#160;&#160;&#160;&#160;July&#160;
		<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/> 
		</span>, Revision&#160;<span style='font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Revision"/></span></td>
    <td colspan="2" style='border-top:none;'> &#160;&#160;
        <span style='text-decoration:underline;font-weight:bold;'>
    <xsl:choose>
      <!--///CER3646; Changed By: EWu; Purpose: Restructure About FPRS Page;rollback-->
      <!--///CR4208; Changed By: EWu; Purpose: SNAP 101 Excel style sheet; List of other components affected: None-->
      <xsl:when test= "/Submissions/Submission/Program/@MainProgram !='SNAP'">
			<xsl:text >&#160;X</xsl:text>
		</xsl:when>
		<xsl:otherwise >
			<xsl:text >__</xsl:text>
		</xsl:otherwise>
    </xsl:choose>
    </span>
   &#160;&#160;&#160;FDPIR </td>  </tr>

</xsl:template>

<xsl:template name="footer2">
	<xsl:param name="currPageNumber" />
  <tr style='mso-height-source:userset;height:10.2pt;'>
    <td colspan="1" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>
    <xsl:choose>  
    <xsl:when test= "/Submissions/Submission/Time/ForCYMonth/@FiscalYear >= 2009">
      <xsl:text >FORM FNS-101 (12-08)</xsl:text>
    </xsl:when>
    <xsl:otherwise >
      <xsl:text >FORM FNS-101 (10-06)</xsl:text>
    </xsl:otherwise>
    </xsl:choose>
    </td>
    
    <td rowspan="2" style='width:10px;font-size:16.0pt;border: 2pt solid;border-right:none;border-bottom:none;border-left:none'>
      <div align="center"> SBU </div>
    </td>
  <!--  <td colspan="1" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-101 (10-06) </td> -->
    <td colspan="5" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>
    No further monies or other benefits may be paid out under these programs unless this report is 
    </td>
    <td colspan="2" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    </td>
    <td colspan="14" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'></td>
  </tr>
  <tr style='mso-height-source:userset;height:20.2pt;'> 
    <td colspan="1" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    
    <td colspan="6" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
      completed and filed in accordance with Title VI of the Civil Rights Act of 1964 and USDA <br/>implementing regulations.
    </td>
    <td colspan="1" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page <xsl:value-of select="$currPageNumber" /> of <xsl:value-of select="$totalPage" /></td>
  </tr>
  </xsl:template>

</xsl:stylesheet>

  