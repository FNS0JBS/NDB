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
	margin:.7in .0in .25in .0in;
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
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	<col style="mso-width-source:userset;width:71.72pt"/>
	
	<tr style='mso-height-source:userset;height:9.5pt;'> 
		<td colspan="10" style='border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-size:6pt;font-weight:bold;'> 
		WIC Reporting Guide
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:9.5pt;'> 
		<td colspan="10" style='mso-number-format:"\@";border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-size:6pt;font-weight:bold;'> 
		January 2002
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:9.5pt;'> 
		<td colspan="10" style='border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-size:6pt;font-weight:bold;'> 
		Exhibit 3-A
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:16.4pt;'> 
		<td colspan="10" style='border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-weight:bold;vertical-align:bottom;'> 
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:14.3pt;'> 
		<td colspan="10" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;font-size:8pt;text-align:center;vertical-align:top;font-weight:bold;'> 
		U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE 
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:20.2pt;'>
		<td colspan="10" style='border-left:none;border-right:none;border-bottom:none;border-top:none;font-size:10.0pt;text-align:center;vertical-align:top;font-weight:bold;'>
		ADDENDUM TO WIC FINANCIAL MANAGEMENT AND PARTICIPATION REPORT - NSA EXPENDITURES
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:42.5pt;'> 
		<td colspan="10" style='text-align:justify;border-top: 1.2pt solid;font-weight:bold;border-right:none;border-left:none;vertical-align:top;'> 
		According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information unless
		it displays a valid OMB Control Number. The valid OMB Control Number for this information collection is 0584 - 0045. The
		time required to complete this information collection is estimated to average 1.7 hours per response, including the time to
		review instructions, search existing data resources, gather the data needed, and complete and review the information collection.
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:28.5pt;'> 
		<td rowspan="2" colspan="3" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;font-weight:bold;'>1.&#160;STATE AGENCY NAME<br/><br/>
		&#160;&#160;&#160;&#160;
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
		<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
		</td>
		<td rowspan="1" colspan="4" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;font-weight:bold;'>2.&#160;7-DIGIT CODE<br/>
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
		</td>
		<td rowspan="2" colspan="3" style='text-align:left;border-top:none;border-left:none;border-bottom:none;border-right:none;vertical-align:top;'><span style='font-weight:bold'>3.&#160;PERIOD COVERED</span><br/><br/>
		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
				&#160;&#160;&#160;&#160;FY&#160;<span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></span>
		</xsl:if>
		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
		<xsl:if test="string-length(/Submissions/Submission/Revision) > 0">
					,&#160;Revision&#160;<span style='font-weight:bold'><xsl:value-of select="/Submissions/Submission/Revision"/></span>
		</xsl:if>	
		</xsl:if>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:28.5pt;'> 
		<td rowspan="1" colspan="4" style='text-align:left;border-left:none;border-bottom:none;vertical-align:top;font-weight:bold;'>4.&#160;FISCAL YEAR<br/>
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:31.1pt;'>
		<td colspan="5" style='text-align:center;border-left:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>STATE LEVEL EXPENDITURES</td>
		<td colspan="5" style='text-align:center;border-right:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>LOCAL LEVEL EXPENDITURES</td>
	</tr>
	<tr style='mso-height-source:userset;height:49.6pt;'>
		<td colspan="1" style='text-align:left;border-bottom:none;border-left:none;vertical-align:middle;font-weight:bold;'>5.&#160;FUNCTIONS/<br/>&#160;&#160;&#160;&#160;ACTIVITIES</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>01<br/>&#160;Program Management </td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>02<br/>&#160;Client <br/>Services</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>03<br/>&#160;Nutrition Education</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>04<br/>&#160;Breast-<br/>Feeding</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>05<br/>&#160;Program Management</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>06<br/>&#160;Client <br/>Services</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>07<br/>&#160;Nutrition Education</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>08<br/>&#160;Breast-<br/> Feeding</td>
		<td colspan="1" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>09<br/>&#160;Total</td>
	</tr>
	<tr style='mso-height-source:userset;height:32.1pt;'>
		<td colspan="1" style='text-align:left;border-bottom:none;border-left:none;vertical-align:middle;font-weight:bold;'>a.&#160;Total Federal<br/> &#160;&#160;&#160;&#160;Outlays</td>
			<xsl:call-template name="printFormSectionIRow">
    		<xsl:with-param name="currRowNumber" select="'5a'"/>
    		</xsl:call-template>
    </tr>
	<tr style='mso-height-source:userset;height:32.1pt;'>
		<td colspan="1" style='text-align:left;border-left:none;vertical-align:middle;font-weight:bold;'>b.&#160;Total State<br/> &#160;&#160;&#160;&#160;Outlays<br/>&#160;&#160;&#160;
		<span style='font-weight:normal;'>(Optional)</span></td>	
			<xsl:call-template name="printFormSectionIRow">
    		<xsl:with-param name="currRowNumber" select="'5b'"/>
    		</xsl:call-template>
	</tr>	
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-bottom:none;border-left:none;vertical-align:top;text-align:left;font-weight:bold;'>6.&#160;Indirect Expense</td>
		<td colspan="3" style='border-bottom:none;border-left:none;vertical-align:top;text-align:left;font-weight:bold;'>b.&#160;Rate</td>
		<td colspan="5" style='border-bottom:none;border-right:none;vertical-align:top;text-align:left;font-weight:bold;'>Signature of Certifying Officer</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;vertical-align:top;'>&#160;</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;'>&#160;</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:right;font-weight:bold;color:blue;mso-number-format:"#,##0.00%"'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6b']/Column[@ColumnOrder='1']/@Value, '#,###.00%', 'number')"/>
		</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;text-align:center;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;font-weight:bold;'>a.&#160;Type of Rate</td>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>&#160;&#160;&#160;&#160;(Place an "X" on appropriate line)</td>
		<td colspan="3" style='border-bottom:none;border-left:none;font-weight:bold;'>c.&#160;Base SE</td>
		<td colspan="5" style='border-bottom:none;border-right:none;font-weight:bold;vertical-align:bottom;'>Name and Title</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>&#160;</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;text-align:right;font-weight:bold;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6c']/Column[@ColumnOrder='1']/@Value, '#,##0','number')"/>
		</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:top;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;font-weight:bold;'>___Provisional</td>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="5" style='border-top:none;border-bottom:none;border-right:none;'>&#160;</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;font-weight:bold;'>___Predetermined</td>
		<td colspan="3" style='border-bottom:none;border-left:none;font-weight:bold;'>d.&#160;Amount</td>
		<td colspan="2" style='border-bottom:none;border-left:none;font-weight:bold;'>Date Report Submitted</td>
		<td colspan="3" style='border-bottom:none;border-right:none;font-weight:bold;'>Telephone Number</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="2" style='border-top:none;border-top:none;border-bottom:none;border-left:none;font-weight:bold;'>___Fixed</td>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-weight:bold;text-align:right;vertical-align:middle;color:blue;'>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='6d']/Column[@ColumnOrder='1']/@Value, '#,##0','number')"/>
		</td>
		<td colspan="1" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'>(Include Area Code)</td>
	</tr>
	<tr style='mso-height-source:userset;height:22.6pt;'>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;vertical-align:top;font-weight:bold;mso-number-format:"\@"'>
			 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</td>
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;font-weight:bold'>
			<xsl:variable name ="Phone"><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber"/></xsl:variable> 
			<xsl:choose>
			<xsl:when test="$Phone !=''">
			<xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber,1,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber,4,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@PhoneNumber,6,4)"/>
			</xsl:when>
			</xsl:choose>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:57.9pt;'>
		<td colspan="10" style='border-bottom:none;border-left:none;border-right:none;font-weight:bold;'>Remarks:
		<br/><xsl:value-of select='/Submissions/Submission/Remarks'/>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:28.3pt;'>
		<td colspan="3" style='border-left:none;font-weight:bold;'>STAMP DATE
			<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/StampDate"/>
    		</span>
    	 </td>
		<td colspan="4" style='font-weight:bold;'>LAST UPDATED BY
			<br/><span style='text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@Name"/>
    		</span>
    	 </td>
		<td colspan="3" style='border-right:none;font-weight:bold;'>LAST UPDATED ON
			<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    		</span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:12.0pt;padding:0pt;vertical-align:bottom;'> 
		<td colspan="5" style='border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-798A (5-00)</td>
		<td colspan="5" style='border-width:0pt;padding:0pt;border: 2pt solid;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'> 
		<td colspan="5" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
		<td colspan="5" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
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
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=8]/@Value,'#,##0','number')"/>
    </td>
     <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;border-right:none;vertical-align:middle;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=9]/@Value,'#,##0','number')"/>
    </td>
	</xsl:template>
</xsl:stylesheet>