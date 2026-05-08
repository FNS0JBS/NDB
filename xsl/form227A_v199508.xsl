<?xml version="1.0"?>
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform" 
      xmlns:msxsl="urn:schemas-microsoft-com:xslt" 
      xmlns:xa="urn:schemas-microsoft-com:xml-analysis:mddataset" 
      xmlns:ndb="ndb" 
      xmlns:ms="urn:schemas-microsoft-com:xslt"
      xmlns:dt="urn:schemas-microsoft-com:datatypes"
      version="1.0">
<xsl:output method='html'/>
<xsl:variable name = "showColNumber">20</xsl:variable> 
<xsl:variable	name = "FINAL_FY"	select = "/Submission/OnCYMonth"> 
</xsl:variable> 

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
	margin:1.0in .0in .25in .0in;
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
<xsl:when test="workbook=1">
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
	<col style="mso-width-source:userset;width:88.5pt"/>
	<col style="mso-width-source:userset;width:67.4pt"/>
	<col style="mso-width-source:userset;width:29.8pt"/>
	<col style="mso-width-source:userset;width:37.6pt"/>
	<col style="mso-width-source:userset;width:57.8pt"/>
	<col style="mso-width-source:userset;width:9.6pt"/>
	<col style="mso-width-source:userset;width:67.4pt"/>
	<col style="mso-width-source:userset;width:67.4pt"/>
	<col style="mso-width-source:userset;width:67.4pt"/>
	<col style="mso-width-source:userset;width:67.4pt"/>
	<col style="mso-width-source:userset;width:24.8pt"/>
	<col style="mso-width-source:userset;width:42.6pt"/>
	<col style="mso-width-source:userset;width:88.5pt"/>
	
	<tr style='mso-height-source:userset;height:18.4pt;'> 
		<td colspan="13" style='border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-weight:bold;vertical-align:bottom;'> 
		FORM APPROVED OMB NO. 0584-0427
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:13.3pt;'> 
		<td colspan="13" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;font-size:8pt;text-align:center;vertical-align:top;font-weight:bold'> 
		U.S. DEPARTMENT OF AGRICULTURE - Food and Consumer Service 
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:20.2pt;'>
		<td colspan="13" style='border-left:none;border-right:none;border-bottom:none;border-top:none;font-size:10.0pt;text-align:center;vertical-align:top;font-weight:bold;'>
		ADDENDUM TO WIC PROGRAM ANNUAL CLOSEOUT REPORT - NSA EXPENDITURES
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:39.5pt;'> 
		<td colspan="13" style='text-align:justify;border-top: 1.2pt solid;font-weight:bold;border-right:none;border-left:none;vertical-align:top;'> 
		Public reporting burden for this collection of information is estimated to average .50 hours per response, including the time for reviewing 
		instructions, searching existing data resources, gathering and maintaining the data needed, and completing and reviewing the collection of information.
		Send comments regarding this burden estimate or any other aspect of this collection of information, including suggestions for reducing this burden,
		to the Department of Agriculture, Clearance Officer, OIRM, P.O. Box 7630, Washington, D.C. 20250.
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:26.4pt;'> 
		<td rowspan="2" colspan="5" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>1.&#160;STATE AGENCY NAME<br/><br/>
		<span style='font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submission/Agency/@Name"/></span>
		</td>
		<td rowspan="1" colspan="6" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>2.&#160;7&#160;-&#160;DIGIT CODE<br/>
		<span style='font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submission/Agency/@AgencyId"/></span>
		</td>
		<td rowspan="2" colspan="2" style='text-align:left;border-top:none;border-left:none;border-bottom:none;border-right:none;vertical-align:top;'>3.&#160;PERIOD COVERED<br/><br/>
		<span style='font-weight:bold;'>&#160;&#160;&#160;&#160;FY&#160;<xsl:value-of select="/Submission/ForCYMonth/@FiscalYear"/>, Revision&#160;<xsl:value-of select="/Submission/Revision"/></span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:26.4pt;'> 
		 <td rowspan="1" colspan="6" style='text-align:left;border-left:none;border-bottom:none;vertical-align:top;'>4.&#160;FISCAL YEAR<br/>
		 <span style='font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submission/ForCYMonth/@FiscalYear"/></span>
		 </td>
 	</tr>
	<tr style='mso-height-source:userset;height:20.1pt;'>
		<td colspan="7" style='text-align:center;border-left:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>STATE LEVEL EXPENDITURES</td>
		<td colspan="6" style='text-align:center;border-right:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>LOCAL LEVEL EXPENDITURES</td>
	</tr>
	<tr style='mso-height-source:userset;height:49.6pt;'>
		<td colspan="1" style='text-align:center;border-bottom:none;border-left:none;vertical-align:middle;font-weight:bold;'>5.&#160;FUNCTIONS/<br/>&#160;&#160;&#160;&#160;ACTIVITIES</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>01<br/>&#160;GENERAL <br/>ADMIN </td>
		<td colspan="2" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>02<br/>&#160;CLIENT <br/>SERVICES</td>
		<td colspan="2" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>03<br/>&#160;NUTRITION EDUCATION</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>04<br/>&#160;BREAST <br/>FEEDING</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>05<br/>&#160;GENERAL <br/>ADMIN</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>06<br/>&#160;CLIENT <br/>SERVICES</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>07<br/>&#160;NUTRITION EDUCATION</td>
		<td colspan="2" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>08<br/>&#160;BREAST <br/>FEEDING</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>09<br/>&#160;<br/>TOTAL</td>
	</tr>	
	<tr style='mso-height-source:userset;height:32.1pt;'>
		<td colspan="1" style='text-align:left;border-bottom:none;border-left:none;vertical-align:middle;'>a.&#160;TOTAL FEDERAL<br/> &#160;&#160;&#160;&#160;OUTLAYS</td>
			<xsl:call-template name="printFormSectionIRow">
    		<xsl:with-param name="currRowNumber" select="'27'"/>
    		</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:32.1pt;'>
		<td colspan="1" style='text-align:left;border-left:none;vertical-align:middle;'>b.&#160;TOTAL STATE<br/> &#160;&#160;&#160;&#160;OUTLAYS<br/>&#160;&#160;&#160;
		<span style='font-weight:normal;'>(OPTIONAL)</span></td>
			<xsl:call-template name="printFormSectionIRow">
    		<xsl:with-param name="currRowNumber" select="'28'"/>
    		</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-bottom:none;border-left:none;vertical-align:top;text-align:left;'>6.&#160;INDIRECT EXPENSE</td>
		<td colspan="5" style='border-bottom:none;border-left:none;vertical-align:top;text-align:left;'>b.&#160;Rate</td>
		<td colspan="5" style='border-bottom:none;border-right:none;vertical-align:top;text-align:left;'>Signature of Certifying Official</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;a. Type of Rate</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:bottom;text-align:right;font-weight:bold;color:blue;mso-number-format:"#,##0;(#,##0).00%"'>
			<xsl:value-of select="format-number(/Submission/SubmissionData/SubmissionCell[@RowNumber='6b']/@CellValue, '#,##0;(#,##0).00%', 'number')"/>
		</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;text-align:center;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;font-weight:bold;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(Place an "X" on appropriate line)</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="4" style='border-bottom:none;border-left:none;border-right:none;'>c.&#160;Base SE</td>
		<td colspan="1" style='border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="5" style='border-bottom:none;border-right:none;'>Name and Title</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;___&#160;&#160;&#160;&#160;PROVISIONAL</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submission/SubmissionData/SubmissionCell[@RowNumber='6c']/@CellValue, '#,##0;(#,##0)', 'number')"/>
		</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:top;font-weight:bold;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:top;'>&#160;</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:20.5pt;'>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;vertical-align:middle;'>&#160;&#160;&#160;&#160;&#160;___&#160;&#160;&#160;&#160;PREDETERMINED</td>
		<td colspan="4" style='border-bottom:none;border-left:none;vertical-align:top;border-right:none;'>d.&#160;Amount</td>
		<td colspan="1" style='border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="3" style='border-bottom:none;border-left:none;vertical-align:top;'>Date Report Submitted</td>
		<td colspan="2" style='border-bottom:none;border-right:none;vertical-align:top;'>Telephone Number<br/>
		(Include Area Code)</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-top:none;border-bottom:none;border-left:none;font-weight:bold;'>&#160;</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-weight:bold;text-align:right;vertical-align:middle;color:blue;'>
			<xsl:value-of select="format-number(/Submission/SubmissionData/SubmissionCell[@RowNumber='6d']/@CellValue, '#,##0;(#,##0)', 'number')"/>
		</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;font-weight:bold;vertical-align:middle;mso-number-format:"\@";'>
			 <xsl:value-of select="ms:format-date(/Submission/SignDate, 'MM/dd/yyyy')"/>
    	</td>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
			<xsl:variable name ="Phone"><xsl:value-of select="/Submission/Agency/@PhoneNumber"/></xsl:variable> 
			<xsl:choose>
			<xsl:when test="$Phone !=''">
			<xsl:value-of select="substring(/Submission/Agency/@PhoneNumber,1,3)"/>-<xsl:value-of select="substring(/Submission/Agency/@PhoneNumber,4,3)"/>-<xsl:value-of select="substring(/Submission/Agency/@PhoneNumber,6,4)"/>
			</xsl:when>
			</xsl:choose>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="3" style='border-top:none;border-top:none;border-bottom:none;border-left:none;vertical-align:bottom;'>&#160;&#160;&#160;&#160;&#160;___&#160;&#160;&#160;&#160;FIXED</td>
		<td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'></td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:45.9pt;'>
		<td colspan="13" style='border-bottom:none;border-left:none;border-right:none;'>REMARKS:
			<span style='font-weight:bold;'><xsl:value-of select='/Submission/Remarks'/></span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:24.3pt;'>
		<td colspan="3" style='border-left:none;'>STAMP DATE
			<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="ms:format-date(/Submission/StampDate, 'MM/dd/yyyy')"/>
    		</span>
    	 </td>
		<td colspan="5" style=''>LAST UPDATED BY
			<br/><span style='text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submission/LastUpdateUser/@Name"/>
    		</span>
    	 </td>
		<td colspan="5" style='border-right:none;'>LAST UPDATED ON
			<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="ms:format-date(/Submission/LastUpdateDate, 'MM/dd/yyyy')"/>
    		</span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:12.0pt;padding:0pt;vertical-align:bottom;'> 
		<td colspan="7" style='border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FCS-227A (8-95) Previous editions obsolete</td>
		<td colspan="6" style='border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
		Printed on <xsl:value-of select="ms:format-date(/Submission/@GenerateDateTime, 'MM/dd/yyyy')"/>
		at <xsl:value-of select="ms:format-time(/Submission/@GenerateDateTime, 'hh:mmtt')"/>
		</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'> 
		<td colspan="7" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
		<td colspan="6" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>
</table>
</body>
</html>

</xsl:template>
<!--			 printFormSectionIRow 						-->
	<xsl:template name="printFormSectionIRow">
	<xsl:param name="currRowNumber"/>
	<td colspan="1">
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
	<td colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
	<td colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='3']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='4']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='5']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='6']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='7']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
    <td colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='8']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
     <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;border-right:none;vertical-align:middle;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='9']/@Value,'#,##0;(#,##0)','number')"/>
    </td>
	</xsl:template>
</xsl:stylesheet>