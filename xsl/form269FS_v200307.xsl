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
<xsl:variable name = "showColNumber">30</xsl:variable> 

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
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showColNumber = 30">
	<xsl:text disable-output-escaping="yes">
	      &lt;x:Print>
	      &lt;x:Scale>92&lt;/x:Scale>
	</xsl:text>
	</xsl:when>
	<xsl:otherwise>
	<xsl:text disable-output-escaping="yes">
	      &lt;x:Print>	      
	  &lt;x:FitToPage/>	   
	</xsl:text>
	</xsl:otherwise>
	</xsl:choose>
	<xsl:text disable-output-escaping="yes">
	       &lt;x:ValidPrinterInfo/>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showColNumber = 30">
	<xsl:text disable-output-escaping="yes">
	    &lt;x:PageBreaks>
	     &lt;x:RowBreaks>
	      &lt;x:RowBreak>
	       &lt;x:Row>36&lt;/x:Row>
	      &lt;/x:RowBreak>
	      &lt;x:RowBreak>
	       &lt;x:Row>72&lt;/x:Row>
	      &lt;/x:RowBreak>
	      &lt;x:RowBreak>
	       &lt;x:Row>108&lt;/x:Row>
	      &lt;/x:RowBreak>
	     &lt;/x:RowBreaks>
	    &lt;/x:PageBreaks>
	 &lt;x:ExcelName>
	  &lt;x:Name>Print_Area&lt;/x:Name>
	  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
	  &lt;x:Formula>=Page!$A$1:$X$110&lt;/x:Formula>
	 &lt;/x:ExcelName>
	</xsl:text>
	</xsl:when>
	</xsl:choose>
	<xsl:text disable-output-escaping="yes">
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
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showColNumber = 30">
	<xsl:text disable-output-escaping="yes">
	      &lt;x:Print>
	      &lt;x:Scale>92&lt;/x:Scale>
	</xsl:text>
	</xsl:when>
	<xsl:otherwise>
	<xsl:text disable-output-escaping="yes">
	      &lt;x:Print>
	  &lt;x:FitToPage/>
	  
	</xsl:text>
	</xsl:otherwise>
	</xsl:choose>
	<xsl:text disable-output-escaping="yes">
	       &lt;x:ValidPrinterInfo/>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showColNumber = 30">
	<xsl:text disable-output-escaping="yes">
	    &lt;x:PageBreaks>
	     &lt;x:RowBreaks>
	      &lt;x:RowBreak>
	       &lt;x:Row>36&lt;/x:Row>
	      &lt;/x:RowBreak>
	      &lt;x:RowBreak>
	       &lt;x:Row>72&lt;/x:Row>
	      &lt;/x:RowBreak>
	      &lt;x:RowBreak>
	       &lt;x:Row>108&lt;/x:Row>
	      &lt;/x:RowBreak>
	     &lt;/x:RowBreaks>
	    &lt;/x:PageBreaks>
	 &lt;x:ExcelName>
	  &lt;x:Name>Print_Area&lt;/x:Name>
	  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
	  &lt;x:Formula>=Page!$A$1:$X$110&lt;/x:Formula>
	 &lt;/x:ExcelName>
	</xsl:text>
	</xsl:when>
	</xsl:choose>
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
   <xsl:choose>
      <xsl:when test="$showColNumber = 30">
	<xsl:call-template name="Col30Form"/>
      </xsl:when>
      <xsl:when test="$showColNumber = 4">
	<xsl:call-template name="Col4Form"/>
      </xsl:when>
      <xsl:when test="$showColNumber = 1">
	<xsl:call-template name="Col1Form"/>
      </xsl:when>
   </xsl:choose>

</body>
</html>

</xsl:template>

<!--			 printFormHead 						-->
<xsl:template name="printFormHead">

  <tr style='mso-height-source:userset;height:11.3pt;font-weight:bold;'> 
    <td colspan="24" style='border-top:none;border-left:none;border-right:none;'> 
      <div align="right"></div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20.2pt;'> 
    <td rowspan = "2" colspan="4" style='border-top: 2pt solid;vertical-align:middle;font-weight:bold;font-size:10.0pt;text-align:center;border-left:none;'>FINANCIAL STATUS REPORT</td>
    <td colspan="11" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'>1. FEDERAL AGENCY &amp; ORGANIZATIONAL ELEMENT TO WHICH REPORT IS SUBMITTED</td>
    <td colspan="3" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'>FEDERAL GRANT OR OTHER NUMBER</td>
    <td colspan="6" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;border-right:none;'>2a. FISCAL YEAR</td>
  </tr>
  <tr style='mso-height-source:userset;height:22.2pt;'> 
    <td colspan="11" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>FOOD AND NUTRITION SERVICE, USDA</td>
    <td colspan="3" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>Letter of Credit <br/>No. 12-35-</td>
    <td colspan="6" style='font-weight:bold;border-top:none;border-right:none;'>
    	<br/>&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:17pt;'> 
    <td colspan="4" style='border-top: 1.2pt solid;border-left:none;border-bottom:none;'>3. RECIPIENT ORGANIZATION (Name and complete address, including 
      <br/>&#160;&#160;&#160;&#160; ZIP code. Also enter assigned State code.)</td>
    <td colspan="6" style='border-top: 1.2pt solid;border-bottom:none;'>4. AGENCY DUNS NUMBER</td>
    <td colspan="5" style='border-top: 1.2pt solid;border-bottom:none;'>5. RECIPIENT ACCOUNT NUMBER OR 
    	<br/> &#160;&#160;&#160;&#160;IDENTIFYING NUMBER</td>
    <td colspan="3" style='border-top: 1.2pt solid;border-bottom:none;'>6. FINAL REPORT</td>
    <td colspan="6" style='border-top: 1.2pt solid;border-right:none;border-bottom:none;'>7. BASIS</td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td rowspan="3" colspan="4" style='font-weight:bold;border-left:none;border-top:none;'><br/>
    &#160;&#160;&#160;&#160;&#160;
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
    <br/>
    &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
    &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
    </td>
    <td colspan="6" style='border-top:none;'>&#160;&#160;&#160;&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@DUNSNumber"/></b></td>
    <td colspan="5" style='mso-number-format:"\@";font-weight:bold;border-top:none;'>
    &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="normalize-space(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId)"/>,<xsl:value-of select="substring(/Submissions/Submission/Program/@ProgramId,6,5)"/></td>
    <td colspan="3" style='border-top:none;text-align:center;'>
	    <xsl:if test="/Submissions/Submission/IsFinal=1"> <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span> YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ NO
		</xsl:if>
	    <xsl:if test="/Submissions/Submission/IsFinal=0">___ YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>  NO
		</xsl:if>
    </td>
    <td colspan="6" style='border-top:none;border-right:none;text-align:center;'>___CASH &#160;&#160;&#160;&#160;&#160;&#160;&#160;___ ACCRUAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="11" style='font-weight:bold;text-align:center;'>8. PROJECT/GRANT PERIOD </td>
    <td colspan="9" style='font-weight:bold;border-right:none;text-align:center;'>9. PERIOD COVERED BY THIS REPORT </td>
  </tr>
    <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td colspan="11" style='mso-number-format:"\@";vertical-align:middle;text-align:center;'>
   FY <b>
   <xsl:value-of select="/Submissions/Submission/Time[1]/ForCYMonth/@FiscalYear"/>
   </b>
    </td>
    <td colspan="9" style='mso-number-format:"\@";vertical-align:middle;text-align:center;border-right:none;'>
    Quarter <b>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalQuarter"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalQuarter"/>
     </b>, FY <b>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/OnCYMonth/@FiscalYear"/>
     </b>,
   	<b><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></b>,
     Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
    </td>
  </tr>


</xsl:template>

<!--			 printFormFoot 						-->
<xsl:template name="printFormFoot">
	<xsl:param name="currPageNumber"/>
	<xsl:param name="totalPageNumber"/>
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td style='vertical-align:bottom;border-left:none;border-bottom:none;'>11. INDIRECT</td>
    <td colspan="10" style=''>a. TYPE OF RATE <br/>
    	<xsl:choose>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 1">
<span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>PROVISIONAL
			    &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:when>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 2">
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>
			     PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:when>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 3">
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>
			     FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:when>
    		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowNumber='11A']/Column[@ColumnOrder='1']/@Value = 4">
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; 
			    <span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span> FIXED
    		</xsl:when>
    		<xsl:otherwise>
			    &#160;&#160;&#160; ___PROVISIONAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ PREDETERMINED &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FINAL &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ FIXED
    		</xsl:otherwise>
    	</xsl:choose>
    </td>
    <td colspan="4" style='border-bottom:none;'>13. CERTIFICATION</td>
    <td colspan="4" rowspan="5" style='border-bottom:none;padding-left:1pt;'>SIGNATURE OF AUTHORIZED CERTIFYING OFFICIAL</td>
    <td colspan="5" rowspan="5" style='border-bottom:none;border-right:none;padding-left:1pt;'>DATE REPORT SUBMITTED
    	<br/> <br/>
    	<span style='text-align:left;font-weight:bold;'>
    	 &#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='border-left:none;border-top:none;border-bottom:none;padding-left:12pt'>EXPENSE</td>
    <td style='border-bottom:none;'>b. RATE</td>
    <td colspan="4" style='border-bottom:none;'>c. BASE</td>
    <td colspan="2" style='border-bottom:none;'>d. TOTAL AMOUNT</td>
    <td colspan="3" style='border-bottom:none;'>e. FEDERAL SHARE</td>
    <td colspan="4" rowspan="7" style='border-top:none;'>I certify to the best of my knowledge and belief 
      that this report is correct and complete and that all outlays and unliquidated 
      obligations are for the purposes set forth in the award documents.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='border-left:none;border-top:none;'>&#160;</td>
    <td style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11B']/Column[@ColumnOrder='1']/@Value,'0.######','number')"/>
	</td>
    <td colspan="4" style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11C']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</td>
    <td colspan="2" style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11D']/Column[@ColumnOrder='1']/@Value,'0.######','number')"/>
	</td>
    <td colspan="3" style='font-weight:bold;color:blue;border-top:none;'>
    	&#160;&#160;&#160;&#160;<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='11E']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="11" style='border-left:none;border-bottom:none;'>12. REMARKS: Attach any explanation deemed necessary or information 
      required by Federal sponsoring agency in</td>
  </tr>
  <tr style='mso-height-source:userset;height:18.5pt;'> 
    <td colspan="11" style='border-left:none;border-top:none;padding-left:12pt;padding-top:0pt;vertical-align:top;'>
    	compliance with governing legislation. <br/>
    	<b>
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
    	</b>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-left:none;'>STAMP/CERTIFY DATE</td>
    <td colspan="4" style=''>LAST UPDATED BY</td>
    <td colspan="4" style=''>LAST UPDATED ON</td>
    <td style='border-right:none;'>NAME</td>
    <td colspan="3" style='border-left:none;text-align:center;'>TITLE</td>
    <td colspan="5" style='border-right:none;text-align:center;'>TELEPHONE NO.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='mso-number-format:"\@";border-top:none;border-bottom:none;border-left:none;'>
    	<span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>
    	<span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="4" style='mso-number-format:"\@";border-top:none;border-bottom:none;'>
    	<span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
    <td style='border-right:none;border-bottom:none;'>&#160;</td>
    <td colspan="3" style='border-left:none;border-bottom:none;text-align:center;'>&#160;</td>
    <td colspan="3" style='padding-left:0pt'>AREA CODE</td>
    <td colspan="2" style='border-right:none;'>NUMBER</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td style='border-right:none;border-top:none;'>&#160;</td>
    <td colspan="3" style='border-left:none;border-top:none;text-align:center;'>&#160;</td>
    <td colspan="2" style=''>&#160;</td>
    <td style=''>-</td>
    <td colspan="2" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="7" style='border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;'>No further monies or other benefits may be paid out under 
      this program unless this</td>
    <td colspan="8" style='border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;'>NOTE: When reordering this form specify &quot;SF-269 FOOD STAMP &quot; </td>
    <td colspan="9" style='text-align:right;border-top: 2pt solid;border-left:none;border-right:none;border-bottom:none;'>STANDARD FORM 269 (7-03) (FOOD STAMP)</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="7" style='border:none;'>report is completed and filed as required be existing regulation (34 C.F.R 256)</td>
    <td colspan="8" style='border:none;'>Exception to SF-269. approved by NARS (11-80)</td>
    <td colspan="9" style='text-align:right;border:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="15" style='border:none;'>FPRS Electronic Version</td>
    <td colspan="9" style='text-align:right;border:none;'>Page <xsl:value-of select="$currPageNumber"/> of <xsl:value-of select="$totalPageNumber"/></td>
  </tr>

</xsl:template>

<!--			 printFormBodyRow 						-->
<xsl:template name="printFormBodyRow">
	<xsl:param name="currRowNumber">-1</xsl:param>
	<xsl:param name="currColOffset">0</xsl:param>
	<xsl:param name="calculatedFlag">0</xsl:param>

	<xsl:choose>
	<xsl:when test=	"$calculatedFlag!=1">
	    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+1)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+2)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+3)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+4)]/@Value,'#,##0','number')"/>
	    </td>
	    <td style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+5)]/@Value,'#,##0','number')"/>
	    </td>
	    <td style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+6)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+7)]/@Value,'#,##0','number')"/>
	    </td>
	    <td style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+8)]/@Value,'#,##0','number')"/>
		</td>
		<td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;'>
		   	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+9)]/@Value,'#,##0','number')"/>
		</td>
		<td colspan="4" style='text-align:right;vertical-align:bottom;border-right:none;'>
		  	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+10)]/@Value,'#,##0','number')"/>
		</td>
	   </xsl:when>
    <xsl:otherwise>
	    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+1)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+2)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+3)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="3" style='text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+4)]/@Value,'#,##0','number')"/>
	    </td>
	    <td style='text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+5)]/@Value,'#,##0','number')"/>
	    </td>
	    <td style='text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+6)]/@Value,'#,##0','number')"/>
	    </td>
	    <td colspan="2" style='text-align:right;vertical-align:bottom;'>
	    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+7)]/@Value,'#,##0','number')"/>
	    </td>
	     <td style='text-align:right;vertical-align:bottom;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+8)]/@Value,'#,##0','number')"/>
		 </td>
		 <td colspan="3" style='text-align:right;vertical-align:bottom;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+9)]/@Value,'#,##0','number')"/>
		 </td>
		 <td colspan="4" style='text-align:right;vertical-align:bottom;border-right:none;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+10)]/@Value,'#,##0','number')"/>
		 </td>
	  	    
    </xsl:otherwise>
    </xsl:choose>
    </xsl:template>
<!--			 printFormBodyRow1 						-->
<xsl:template name="printFormBodyRow1">
	<xsl:param name="currRowNumber">-1</xsl:param>
	<xsl:param name="currColOffset"/>
	<xsl:param name="calculatedFlag"/>
	<xsl:choose>
<xsl:when test=	"$calculatedFlag=1">	
<xsl:if test="$currColOffset=20">
	       <td colspan="2" style='text-align:right;vertical-align:bottom;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+11)]/@Value,'#,##0','number')"/>
		    </td>
		    <td colspan="2" style='text-align:right;vertical-align:bottom;border-right:none;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+12)]/@Value,'#,##0','number')"/>
		    </td> 
	  </xsl:if>      
</xsl:when>	

<xsl:when test=	"$calculatedFlag!=1">	
<xsl:if test="$currColOffset=20">
	       <td colspan="2" style='color:blue;text-align:right;vertical-align:bottom;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+11)]/@Value,'#,##0','number')"/>
		    </td>
		    <td colspan="2" style='color:blue;text-align:right;vertical-align:bottom;border-right:none;'>
		    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=string($currColOffset+12)]/@Value,'#,##0','number')"/>
		    </td> 
	  </xsl:if>      
</xsl:when>	
<xsl:otherwise/>
</xsl:choose>

</xsl:template>

<xsl:template name="Col30Form">

<table cellspacing="0">
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:80.6pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:49.0pt"/>
<col style="mso-width-source:userset;width:28.8pt"/>
<col style="mso-width-source:userset;width:25.9pt"/>
<col style="mso-width-source:userset;width:23.1pt"/>
<col style="mso-width-source:userset;width:28.8pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:17.3pt"/>
<col style="mso-width-source:userset;width:37.4pt"/>
<col style="mso-width-source:userset;width:54.7pt"/>
<col style="mso-width-source:userset;width:11.5pt"/>
<col style="mso-width-source:userset;width:20.1pt"/>
<col style="mso-width-source:userset;width:23.1pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:11.5pt"/>
<col style="mso-width-source:userset;width:31.8pt"/>
<!-- page 1 -->
	<xsl:call-template name="printFormHead"/>

  <tr style='mso-height-source:userset;height:11.5pt;'> 
    <td colspan="3" style='width:141.7pt;font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;'>10. STATUS OF FUNDS</td>
    <td colspan="21" style='width:563.9pt;font-size:8.0pt;font-weight:bold;border-left:none;border-right:none;'> 
      <div align="center">FOOD STAMP PROGRAM</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="2" style='width:62.4pt;border-bottom:none;'>01</td>
    <td colspan="2" style='width:56.7pt;border-bottom:none;'>02</td>
    <td colspan="2" style='width:53.8pt;border-bottom:none;'>03</td>
    <td colspan="3" style='width:56.7pt;border-bottom:none;'>04</td>
    <td style='width:56.7pt;border-bottom:none;'>05</td>
    <td style='width:56.7pt;border-bottom:none;'>06</td>
    <td colspan="2" style='width:53.8pt;border-bottom:none;'>07</td>
    <td style='width:53.8pt;border-bottom:none;'>08</td>
    <td colspan="3" style='width:53.8pt;border-bottom:none;'>09</td>
    <td colspan="4" style='width:59.5pt;border-bottom:none;border-right:none;'>10</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-bottom:none;'>CERTIFICATION</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>COUPON</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>PERFORMANCE</td>
    <td colspan="3" style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>REPORTING</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>50% FUNDING</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>75% FUNDING</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>ADP OPER</td>
    <td style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>FAIR</td>
    <td colspan="3" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>OTHER</td>
    <td colspan="4" style='font-size:5.0pt;width:59.5pt;border-top:none;border-right:none;border-bottom:none;'>TOTAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-top:none;'>&#160;</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-top:none;'>&#160;</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>ISSUANCE</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>QUAL. CNTL.</td>
    <td colspan="3" style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>MGT.EVAL.</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>FRAUD CNTL.</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>FRAUD CNTL.</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>&#160;</td>
    <td style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>HEARING</td>
    <td colspan="3" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>ACTIVITIES</td>
    <td colspan="4" style='font-size:5.0pt;width:59.5pt;border-top:none;border-right:none;border-top:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10a'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10b'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10c'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>d. Net outlays this report period <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10d'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>e. Net outlays to date<br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10e'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10f'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'> 
      <p>g. Total Federal share of outlays<br/>
        <span style='font-style:italic'>&#160;&#160;&#160;(Line e minus line f)</span></p>
    </td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10g'"/>
     	<xsl:with-param name="calculatedFlag" select="1"/>
   </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10h'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>i. Less: Non-Federal share of unliquidated <br/>
    <span>&#160;&#160;&#160;obligations shown on line h</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10i'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10j'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>k. Total Federal share of outlays<br/>
     <span>&#160;&#160;&#160;and unliquidated obligations </span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10k'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>l. Total cumulative amount of Federal<br/>
    <span>&#160;&#160;&#160;funds authorized</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10l'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10m'"/>
    </xsl:call-template>
  </tr>

	<xsl:call-template name="printFormFoot">
	   <xsl:with-param name="currPageNumber" select="1"/>
	   <xsl:with-param name="totalPageNumber" select="4"/>  
	</xsl:call-template>  

  <PageBreaks/>
  <tr style='mso-height-source:userset;height:4pt;page-break-before: always; '> 
    <td colspan="24" style='border:none;'></td>
  </tr>
  
  
  
<!-- page 2 -->
	<xsl:call-template name="printFormHead"/>

  <tr style='mso-height-source:userset;height:11.5pt;'> 
    <td colspan="3" style='width:141.7pt;font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;'>10. STATUS OF FUNDS</td>
    <td colspan="21" style='width:563.9pt;font-size:8.0pt;font-weight:bold;border-left:none;border-right:none;'> 
      <div align="center">FOOD STAMP PROGRAM</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="2" style='width:62.4pt;border-bottom:none;'>11</td>
    <td colspan="2" style='width:56.7pt;border-bottom:none;'>12</td>
    <td colspan="2" style='width:53.8pt;border-bottom:none;'>13</td>
    <td colspan="3" style='width:56.7pt;border-bottom:none;'>14</td>
    <td style='width:56.7pt;border-bottom:none;'>15</td>
    <td style='width:56.7pt;border-bottom:none;'>16</td>
    <td colspan="2" style='width:53.8pt;border-bottom:none;'>17</td>
    <td style='width:53.8pt;border-bottom:none;'>18</td>
    <td colspan="3" style='width:53.8pt;border-bottom:none;'>19</td>
    <td colspan="4" style='width:59.5pt;border-bottom:none;border-right:none;'>20</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-bottom:none;'>E&amp;T</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>E&amp;T</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>E&amp;T</td>
    <td colspan="3" style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>E&amp;T</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>OPTIONAL</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>NUTRITION</td>
    <td style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="3" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="4" style='font-size:5.0pt;width:59.5pt;border-top:none;border-right:none;border-bottom:none;'>PAGE 2</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='font-size:5.0pt;width:141.7pt;border-top:none;border-left:none;border-top:none;'>&#160;</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-top:none;'>100% GRANT</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>50% GRANT</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>DEPENDENT CARE</td>
    <td colspan="3" style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>TRANS. &amp; OTHER</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>WORKFARE</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>OUTREACH</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>EDUCATION</td>
    <td style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>REINVESTMENT</td>
    <td colspan="3" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>SAVE</td>
    <td colspan="4" style='font-size:5.0pt;width:59.5pt;border-top:none;border-right:none;border-top:none;'>SUBTOTAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10a'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10b'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10c'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>d. Net outlays this report period <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10d'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>e. Net outlays to date <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10e'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10f'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'> 
      <p>g. Total Federal share of outlays<br/>
        <span style='font-style:italic'>(Line e minus line f)</span></p>
    </td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10g'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10h'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>i. Less: Non-Federal share of unliquidated <br/>
    <span>&#160;&#160;&#160;obligations shown on line h</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10i'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10j'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>k. Total Federal share of outlays<br/>
     <span>&#160;&#160;&#160;and unliquidated obligations </span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10k'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>l. Total cumulative amount of Federal<br/>
    <span>&#160;&#160;&#160;funds authorized</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10l'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10m'"/>
    	<xsl:with-param name="currColOffset" select="10"/>
    </xsl:call-template>
  </tr>

	<xsl:call-template name="printFormFoot">
	   <xsl:with-param name="currPageNumber" select="2"/>
	   <xsl:with-param name="totalPageNumber" select="4"/>  
	</xsl:call-template>  

  <PageBreaks/>
  <tr style='mso-height-source:userset;height:4pt;page-break-before: always; '> 
    <td colspan="24" style='border:none;'></td>
  </tr>




<!-- page 3 -->
	<xsl:call-template name="printFormHead"/>

  <tr style='mso-height-source:userset;height:11.5pt;'> 
    <td colspan="3" style='width:141.7pt;font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;'>10. STATUS OF FUNDS</td>
    <td colspan="21" style='width:563.9pt;font-size:8.0pt;font-weight:bold;border-left:none;border-right:none;'> 
      <div align="center">FOOD STAMP PROGRAM</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="2" style='width:62.4pt;border-bottom:none;'>21</td>
    <td colspan="2" style='width:56.7pt;border-bottom:none;'>22</td>
    <td colspan="2" style='width:53.8pt;border-bottom:none;'>23</td>
    <td colspan="3" style='width:56.7pt;border-bottom:none;'>24</td>
    <td style='width:56.7pt;border-bottom:none;'>25</td>
    <td style='width:56.7pt;border-bottom:none;'>26</td>
    <td colspan="2" style='width:53.8pt;border-bottom:none;'>27</td>
    <td style='width:53.8pt;border-bottom:none;'>28</td>
    <td colspan="3" style='width:53.8pt;border-bottom:none;'>29</td>
    <td colspan="4" style='width:59.5pt;border-bottom:none;border-right:none;'>30</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-bottom:none;'>50% FUNDING</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>63% FUNDING</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>75% FUNDING</td>
    <td colspan="3" style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>EBT</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>ISSUANCE</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;'>EBT</td>
    <td colspan="2" style='font-size:4.0pt;width:53.8pt;border-top:none;border-bottom:none;'>UNSPECIFIED</td>
    <td style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>E&amp;T</td>
    <td colspan="3" style='font-size:5.0pt;width:53.8pt;border-top:none;border-bottom:none;'>DoD</td>
    <td colspan="4" style='font-size:5.0pt;width:59.5pt;border-top:none;border-right:none;border-bottom:none;'>PAGE 3</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-top:none;'>&#160;</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-top:none;'>ADP DEV.</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>ADP DEV.</td>
    <td colspan="2" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>ADP DEV.</td>
    <td colspan="3" style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>ISSUANCE</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>INDIRECT</td>
    <td style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;'>STARTUP</td>
    <td colspan="2" style='font-size:4.0pt;width:53.8pt;border-top:none;border-top:none;'>PORTION OF OTHER</td>
    <td style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>ABAWD GRANT</td>
    <td colspan="3" style='font-size:5.0pt;width:53.8pt;border-top:none;border-top:none;'>Appropriations</td>
    <td colspan="4" style='font-size:5.0pt;width:59.5pt;border-top:none;border-right:none;border-top:none;'>SUBTOTAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10a'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10b'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10c'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>d. Net outlays this report period <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10d'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>e. Net outlays to date <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10e'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10f'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'> 
      <p>g. Total Federal share of outlays<br/>
        <span style='font-style:italic'>&#160;&#160;&#160;(Line e minus line f)</span></p>
    </td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10g'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10h'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>i. Less: Non-Federal share of unliquidated <br/>
    <span>&#160;&#160;&#160;obligations shown on line h</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10i'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10j'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>k. Total Federal share of outlays<br/>
     <span>&#160;&#160;&#160;and unliquidated obligations </span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10k'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>l. Total cumulative amount of Federal<br/>
    <span>&#160;&#160;&#160;funds authorized</span></td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10l'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
	<xsl:call-template name="printFormBodyRow">
    	<xsl:with-param name="currRowNumber" select="'10m'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
	<xsl:call-template name="printFormFoot">
	   <xsl:with-param name="currPageNumber" select="3"/>
	   <xsl:with-param name="totalPageNumber" select="4"/>  
	</xsl:call-template>  


<PageBreaks/>
  <tr style='mso-height-source:userset;height:4pt;page-break-before: always; '> 
    <td colspan="24" style='border:none;'></td>
  </tr>
  

<!--page 4, change3-->
<xsl:call-template name="printFormHead"/>

<tr style='mso-height-source:userset;height:11.5pt;'> 
    <td colspan="3" style='width:141.7pt;font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;'>10. STATUS OF FUNDS</td>
    <td colspan="21" style='width:563.9pt;font-size:8.0pt;font-weight:bold;border-left:none;border-right:none;'> 
      <div align="center">FOOD STAMP PROGRAM</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="2" style='width:62.4pt;border-bottom:none;'>31</td>
    <td colspan="2" style='width:56.7pt;border-bottom:none;border-right:none;'>32</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-bottom:none;'>BENEFIT</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>ENHANCED</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-top:none;'>&#160;</td>
    <td colspan="2" style='font-size:5.0pt;width:62.4pt;border-top:none;border-top:none;'>DATA</td>
    <td colspan="2" style='font-size:5.0pt;width:56.7pt;border-top:none;border-top:none;border-right:none;'>FUND-QC</td>
   </tr>
   
<tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10a'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10b'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10c'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>d. Net outlays this report period <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span></td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10d'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>e. Net outlays to date <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span></td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10e'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10f'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'> 
      <p>g. Total Federal share of outlays<br/>
        <span style='font-style:italic'>(Line e minus line f)</span></p>
    </td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10g'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10h'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>i. Less: Non-Federal share of unliquidated <br/>
    <span>&#160;&#160;&#160;obligations shown on line h</span></td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10i'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10j'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>k. Total Federal share of outlays<br/>
     <span>&#160;&#160;&#160;and unliquidated obligations </span></td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10k'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>l. Total cumulative amount of Federal<br/>
    <span>&#160;&#160;&#160;funds authorized</span></td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10l'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
	<xsl:call-template name="printFormBodyRow1">
    	<xsl:with-param name="currRowNumber" select="'10m'"/>
    	<xsl:with-param name="currColOffset" select="20"/>
    </xsl:call-template>
  </tr>

	<xsl:call-template name="printFormFoot">
	   <xsl:with-param name="currPageNumber" select="4"/>
	   <xsl:with-param name="totalPageNumber" select="4"/>  
	</xsl:call-template>  
</table>


</xsl:template>






<xsl:template name="Col1Form">

<table cellspacing="0">
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:80.6pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:49.0pt"/>
<col style="mso-width-source:userset;width:28.8pt"/>
<col style="mso-width-source:userset;width:25.9pt"/>
<col style="mso-width-source:userset;width:23.1pt"/>
<col style="mso-width-source:userset;width:28.8pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:17.3pt"/>
<col style="mso-width-source:userset;width:37.4pt"/>
<col style="mso-width-source:userset;width:54.7pt"/>
<col style="mso-width-source:userset;width:11.5pt"/>
<col style="mso-width-source:userset;width:20.1pt"/>
<col style="mso-width-source:userset;width:23.1pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:11.5pt"/>
<col style="mso-width-source:userset;width:31.8pt"/>
<!-- page 1 -->
  <tr style='mso-height-source:userset;height:11.3pt;font-weight:bold;'> 
    <td colspan="24" style='width:705.6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right"></div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20.2pt;'> 
    <td rowspan = "2" colspan="4" style='border-top: 2pt solid;vertical-align:middle;font-weight:bold;font-size:10.0pt;text-align:center;border-left:none;'>FINANCIAL STATUS REPORT</td>
    <td colspan="11" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'>1. FEDERAL AGENCY &amp; ORGANIZATIONAL ELEMENT TO WHICH REPORT IS SUBMITED</td>
    <td colspan="3" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'>FEDERAL GRANT OR OTHER NUMBER</td>
    <td colspan="6" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;border-right:none;'>2a. FISCAL YEAR</td>
  </tr>
  <tr style='mso-height-source:userset;height:22.2pt;'> 
    <td colspan="11" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>FOOD AND NUTRITION SERVICE, USDA</td>
    <td colspan="3" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>Letter of Credit <br/>No. 12-35-</td>
    <td colspan="6" style='border-top:none;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17pt;'> 
    <td colspan="4" style='border-top: 1.2pt solid;border-left:none;border-bottom:none;'>3. RECIPIENT ORGANIZATION (Name and complete address, including 
      <br/>&#160;&#160;&#160;&#160; ZIP code. Also enter assigned State code.)</td>
    <td colspan="6" style='border-top: 1.2pt solid;border-bottom:none;'>4. EMPLOYER IDENTIFICATION NUMBER</td>
    <td colspan="5" style='border-top: 1.2pt solid;border-bottom:none;'>5. RECIPIENT ACCOUNT NUMBER OR 
    	<br/> &#160;&#160;&#160;&#160;IDENTIFYING NUMBER</td>
    <td colspan="3" style='border-top: 1.2pt solid;border-bottom:none;'>6. FINAL REPORT</td>
    <td colspan="6" style='border-top: 1.2pt solid;border-right:none;border-bottom:none;'>7. BASIS</td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="4" style='border-left:none;border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="6" style='border-top:none;'>&#160;</td>
    <td colspan="5" style='border-top:none;'>&#160;</td>
    <td colspan="3" style='border-top:none;text-align:center;'>___ YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;___ NO</td>
    <td colspan="6" style='border-top:none;border-right:none;text-align:center;'>___CASH &#160;&#160;&#160;&#160;&#160;&#160;&#160;___ ACCRUAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="4" style='width:198.4pt;border-left:none;border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="11" style='width:303.3pt;font-weight:bold;text-align:center;'>8. PROJECT/GRANT PERIOD </td>
    <td colspan="9" style='width:203.9pt;font-weight:bold;border-right:none;text-align:center;'>9. PERIOD COVERED BY THIS REPORT</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td colspan="4" style='border-left:none;border-top:none;'>&#160;</td>
    <td colspan="11" style=''>&#160;</td>
    <td colspan="9" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td colspan="4" style='border-left:none;border-top:none;'>&#160;</td>
    <td colspan="11" style=''>&#160;</td>
    <td colspan="9" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:11.5pt;'> 
    <td colspan="3" style='width:141.7pt;font-size:8.0pt;font-weight:bold;border-right:none;border-left:none;'>10. STATUS OF FUNDS</td>
    <td colspan="21" style='width:563.9pt;font-size:8.0pt;font-weight:bold;border-left:none;border-right:none;'> 
      <div align="center">FOOD STAMP PROGRAM</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="21" style='width:563.9pt;border-bottom:none;border-right:none;'>01</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
    <td colspan="21" style='width:563.9pt;border-top:none;border-bottom:none;border-right:none;'>TOTAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>d. Net outlays this report period <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span></td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>e. Net outlays to date<br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span></td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'> 
      <p>g. Total Federal share of outlays<br/>
        <span style='font-style:italic'>&#160;&#160;&#160;(Line e minus line f)</span></p>
    </td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>i. Less: Non-Federal share of unliquidated <br/>
    <span>&#160;&#160;&#160;obligations shown on line h</span></td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>k. Total Federal share of outlays<br/>
     <span>&#160;&#160;&#160;and unliquidated obligations </span></td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>l. Total cumulative amount of Federal<br/>
    <span>&#160;&#160;&#160;funds authorized</span></td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
    <td colspan="21" style='width:563.9pt;vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td style='width:56.7pt;vertical-align:bottom;border-left:none;border-bottom:none;'>11. INDIRECT</td>
    <td colspan="10" style=''>a. TYPE OF RATE </td>
    <td colspan="4" style='border-bottom:none;'>13. CERTIFICATION</td>
    <td colspan="4" rowspan="5" style='border-bottom:none;padding-left:1pt;'>SIGNATURE OF AUTHORIZED CERTIFYING OFFICIAL</td>
    <td colspan="5" rowspan="5" style='border-bottom:none;border-right:none;padding-left:1pt;'>DATE REPORT SUBMITTED</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='width:56.7pt;border-left:none;border-top:none;border-bottom:none;padding-left:12pt'>EXPENSE</td>
    <td style='width:79.3pt;border-bottom:none;'>b. RATE</td>
    <td colspan="4" style='width:76.6pt;border-bottom:none;'>c. BASE</td>
    <td colspan="2" style='width:76.5pt;border-bottom:none;'>d. TOTAL AMOUNT</td>
    <td colspan="3" style='width:76.5pt;border-bottom:none;'>e. FEDERAL SHARE</td>
    <td colspan="4" rowspan="7" style='width:136.1pt;border-top:none;'>I certify to the best of my knowledge and belief 
      that this report is correct and complete and that all outlays and unliquidated 
      obligations are for the purposes set forth in the award documents.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='width:56.7pt;border-left:none;border-top:none;'>&#160;</td>
    <td style='width:79.3pt;border-top:none;'>&#160;</td>
    <td colspan="4" style='width:76.6pt;border-top:none;'>&#160;</td>
    <td colspan="2" style='width:76.5pt;border-top:none;'>&#160;</td>
    <td colspan="3" style='width:76.5pt;border-top:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="11" style='width:365.6pt;border-left:none;border-bottom:none;'>12. REMARKS: Attach any explanation deemed necessary or information 
      required by Federal sponsoring agency in</td>
  </tr>
  <tr style='mso-height-source:userset;height:18.5pt;'> 
    <td colspan="11" style='border-left:none;border-top:none;padding-left:12pt;padding-top:0pt;vertical-align:top;'>compliance with governing legislation.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-left:none;'>STAMP/CERTIFY DATE</td>
    <td colspan="4" style=''>LAST UPDATED BY</td>
    <td colspan="4" style=''>LAST UPDATED ON</td>
    <td style='border-right:none;'>NAME</td>
    <td colspan="3" style='border-left:none;text-align:center;'>TITLE</td>
    <td colspan="5" style='border-right:none;text-align:center;'>TELEPHONE NO.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td style='border-right:none;border-bottom:none;'>&#160;</td>
    <td colspan="3" style='border-left:none;border-bottom:none;text-align:center;'>&#160;</td>
    <td colspan="3" style='padding-left:0pt'>AREA CODE</td>
    <td colspan="2" style='border-right:none;'>NUMBER</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td style='border-right:none;border-top:none;'>&#160;</td>
    <td colspan="3" style='border-left:none;border-top:none;text-align:center;'>&#160;</td>
    <td colspan="2" style=''>&#160;</td>
    <td style=''>-</td>
    <td colspan="2" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="7" style='border-top: 2pt solid;border-bottom:none;border-left:none;border-right:none;'>No further monies or other benefits may be paid out under 
      this program unless this</td>
    <td colspan="8" style='border-top: 2pt solid;border-bottom:none;border-left:none;border-right:none;'>NOTE: When reordering this form specify &quot;SF-269 Food 
      Stamp&quot; </td>
    <td colspan="9" style='border-top: 2pt solid;text-align:right;border-bottom:none;border-left:none;border-right:none;'>STANDARD FORM 269 (7-03) (FOOD STAMP)</td>
  </tr>
  <tr style='mso-height-source:userset;height:7.5pt;'> 
    <td colspan="7" style='border:none;'>report is completed and filed as required be existing regulation (34 C.F.R 256)</td>
    <td colspan="8" style='border:none;'>Exception to SF-269. approved by NARS (11-80)</td>
    <td colspan="9" style='text-align:right;border:none;'>Printed on at</td>
  </tr>
  <tr style='mso-height-source:userset;height:7.5pt;'> 
    <td colspan="15" style='border:none;'>FPRS Electronic Version</td>
    <td colspan="9" style='text-align:right;border:none;'>Page 1 of 1</td>
  </tr>
</table>
</xsl:template>



<xsl:template name="Col4Form">

<table cellspacing="0">
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:80.6pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:49.0pt"/>
<col style="mso-width-source:userset;width:28.8pt"/>
<col style="mso-width-source:userset;width:25.9pt"/>
<col style="mso-width-source:userset;width:23.1pt"/>
<col style="mso-width-source:userset;width:28.8pt"/>
<col style="mso-width-source:userset;width:5.8pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:57.6pt"/>
<col style="mso-width-source:userset;width:17.3pt"/>
<col style="mso-width-source:userset;width:37.4pt"/>
<col style="mso-width-source:userset;width:54.7pt"/>
<col style="mso-width-source:userset;width:11.5pt"/>
<col style="mso-width-source:userset;width:20.1pt"/>
<col style="mso-width-source:userset;width:23.1pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:8.6pt"/>
<col style="mso-width-source:userset;width:11.5pt"/>
<col style="mso-width-source:userset;width:31.8pt"/>
<!-- page 1 -->
  <tr style='mso-height-source:userset;height:11.3pt;font-weight:bold;'> 
    <td colspan="24" style='width:705.6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right"></div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20.2pt;'> 
    <td rowspan = "2" colspan="4" style='border-top: 2pt solid;vertical-align:middle;font-weight:bold;font-size:10.0pt;text-align:center;border-left:none;'>FINANCIAL STATUS REPORT</td>
    <td colspan="11" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'>1. FEDERAL AGENCY &amp; ORGANIZATIONAL ELEMENT TO WHICH REPORT IS SUBMITED</td>
    <td colspan="3" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;'>FEDERAL GRANT OR OTHER NUMBER</td>
    <td colspan="6" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;border-right:none;'>2a. FISCAL YEAR</td>
  </tr>
  <tr style='mso-height-source:userset;height:22.2pt;'> 
    <td colspan="11" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>FOOD AND NUTRITION SERVICE, USDA</td>
    <td colspan="3" style='font-weight:bold;font-size:8.0pt;text-align:center;border-top:none;'>Letter of Credit <br/>No. 12-35-</td>
    <td colspan="6" style='border-top:none;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17pt;'> 
    <td colspan="4" style='border-top: 1.2pt solid;border-left:none;border-bottom:none;'>3. RECIPIENT ORGANIZATION (Name and complete address, including 
      <br/>&#160;&#160;&#160;&#160; ZIP code. Also enter assigned State code.)</td>
    <td colspan="6" style='border-top: 1.2pt solid;border-bottom:none;'>4. EMPLOYER IDENTIFICATION NUMBER</td>
    <td colspan="5" style='border-top: 1.2pt solid;border-bottom:none;'>5. RECIPIENT ACCOUNT NUMBER OR 
    	<br/> &#160;&#160;&#160;&#160;IDENTIFYING NUMBER</td>
    <td colspan="3" style='border-top: 1.2pt solid;border-bottom:none;'>6. FINAL REPORT</td>
    <td colspan="6" style='border-top: 1.2pt solid;border-right:none;border-bottom:none;'>7. BASIS</td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="4" style='border-left:none;border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="6" style='border-top:none;'>&#160;</td>
    <td colspan="5" style='border-top:none;'>&#160;</td>
    <td colspan="3" style='border-top:none;text-align:center;'>___ YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;___ NO</td>
    <td colspan="6" style='border-top:none;border-right:none;text-align:center;'>___CASH &#160;&#160;&#160;&#160;&#160;&#160;&#160;___ ACCRUAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="4" style='width:198.4pt;border-left:none;border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="11" style='width:303.3pt;font-weight:bold;text-align:center;'>8. PROJECT/GRANT PERIOD </td>
    <td colspan="9" style='width:203.9pt;font-weight:bold;border-right:none;text-align:center;'>9. PERIOD COVERED BY THIS REPORT</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td colspan="4" style='border-left:none;border-top:none;'>&#160;</td>
    <td colspan="11" style=''>&#160;</td>
    <td colspan="9" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td colspan="4" style='border-left:none;border-top:none;'>&#160;</td>
    <td colspan="11" style=''>&#160;</td>
    <td colspan="9" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:11.5pt;'> 
    <td colspan="3" style='width:141.7pt;font-size:8.0pt;font-weight:bold;border-left:none;'>10. STATUS OF FUNDS</td>
    <td colspan="21" style='width:563.9pt;font-size:8.0pt;font-weight:bold;border-right:none;'> 
      <div align="center">FOOD STAMP PROGRAM</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-left:none;border-bottom:none;'>&#160;</td>
    <td colspan="5" style='border-bottom:none;'>01</td>
    <td colspan="5" style='border-bottom:none;'>02</td>
    <td colspan="4" style='border-bottom:none;'>03</td>
    <td colspan="7" style='border-bottom:none;border-right:none;'>04</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.1pt;text-align:center;'> 
    <td colspan="3" style='width:141.7pt;border-top:none;border-left:none;border-bottom:none;'>PROGRAMS/FUNCTIONS/ACTIVITIES</td>
    <td colspan="5" style='border-top:none;border-bottom:none;'>CERTIFICATION</td>
    <td colspan="5" style='border-top:none;border-bottom:none;'>ISSUANCE</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>PERFORMANCE</td>
    <td colspan="7" style='border-top:none;border-bottom:none;border-right:none;'>REPORTING</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>a. Net outlays previously reported</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>b. Total outlays this report period</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;vertical-align:bottom;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>c. Less: Program Income credits</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>d. Net outlays this report period <br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line b minus line c)</span></td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>e. Net outlays to date<br/>
      <span style='font-style:italic'>&#160;&#160;&#160;(Line a plus line d)</span></td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>f. Less: Non-Federal share of outlays</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'> 
      <p>g. Total Federal share of outlays<br/>
        <span style='font-style:italic'>&#160;&#160;&#160;(Line e minus line f)</span></p>
    </td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>h. Total unliquidated obligations</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>i. Less: Non-Federal share of unliquidated <br/>
    <span>&#160;&#160;&#160;obligations shown on line h</span></td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>j. Federal share of unliquidated obligations</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>k. Total Federal share of outlays<br/>
     <span>&#160;&#160;&#160;and unliquidated obligations </span></td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>l. Total cumulative amount of Federal<br/>
    <span>&#160;&#160;&#160;funds authorized</span></td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:17.9pt;'> 
    <td colspan="3" style='width:141.7pt;vertical-align:bottom;border-left:none;'>m. Unobligated balance of Federal funds</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="5" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="4" style='vertical-align:bottom;'>&#160;</td>
    <td colspan="7" style='vertical-align:bottom;border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td style='width:56.7pt;vertical-align:bottom;border-left:none;border-bottom:none;'>11. INDIRECT</td>
    <td colspan="10" style=''>a. TYPE OF RATE </td>
    <td colspan="4" style='border-bottom:none;'>13. CERTIFICATION</td>
    <td colspan="4" rowspan="5" style='border-bottom:none;padding-left:1pt;'>SIGNATURE OF AUTHORIZED CERTIFYING OFFICIAL</td>
    <td colspan="5" rowspan="5" style='border-bottom:none;border-right:none;padding-left:1pt;'>DATE REPORT SUBMITTED</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='width:56.7pt;border-left:none;border-top:none;border-bottom:none;padding-left:12pt'>EXPENSE</td>
    <td style='width:79.3pt;border-bottom:none;'>b. RATE</td>
    <td colspan="4" style='width:76.6pt;border-bottom:none;'>c. BASE</td>
    <td colspan="2" style='width:76.5pt;border-bottom:none;'>d. TOTAL AMOUNT</td>
    <td colspan="3" style='width:76.5pt;border-bottom:none;'>e. FEDERAL SHARE</td>
    <td colspan="4" rowspan="7" style='width:136.1pt;border-top:none;'>I certify to the best of my knowledge and belief 
      that this report is correct and complete and that all outlays and unliquidated 
      obligations are for the purposes set forth in the award documents.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td style='width:56.7pt;border-left:none;border-top:none;'>&#160;</td>
    <td style='width:79.3pt;border-top:none;'>&#160;</td>
    <td colspan="4" style='width:76.6pt;border-top:none;'>&#160;</td>
    <td colspan="2" style='width:76.5pt;border-top:none;'>&#160;</td>
    <td colspan="3" style='width:76.5pt;border-top:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="11" style='width:365.6pt;border-left:none;border-bottom:none;'>12. REMARKS: Attach any explanation deemed necessary or information 
      required by Federal sponsoring agency in</td>
  </tr>
  <tr style='mso-height-source:userset;height:18.5pt;'> 
    <td colspan="11" style='border-left:none;border-top:none;padding-left:12pt;padding-top:0pt;vertical-align:top;'>compliance with governing legislation.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-left:none;'>STAMP/CERTIFY DATE</td>
    <td colspan="4" style=''>LAST UPDATED BY</td>
    <td colspan="4" style=''>LAST UPDATED ON</td>
    <td style='border-right:none;'>NAME</td>
    <td colspan="3" style='border-left:none;text-align:center;'>TITLE</td>
    <td colspan="5" style='border-right:none;text-align:center;'>TELEPHONE NO.</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td style='border-right:none;border-bottom:none;'>&#160;</td>
    <td colspan="3" style='border-left:none;border-bottom:none;text-align:center;'>&#160;</td>
    <td colspan="3" style='padding-left:0pt'>AREA CODE</td>
    <td colspan="2" style='border-right:none;'>NUMBER</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.5pt;'> 
    <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td colspan="4" style='border-top:none;border-bottom:none;'>&#160;</td>
    <td style='border-right:none;border-top:none;'>&#160;</td>
    <td colspan="3" style='border-left:none;border-top:none;text-align:center;'>&#160;</td>
    <td colspan="2" style=''>&#160;</td>
    <td style=''>-</td>
    <td colspan="2" style='border-right:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="7" style='border-top: 2pt solid;border-bottom:none;border-left:none;border-right:none;'>No further monies or other benefits may be paid out under 
      this program unless this</td>
    <td colspan="8" style='border-top: 2pt solid;border-bottom:none;border-left:none;border-right:none;'>NOTE: When reordering this form specify &quot;SF-269 Food 
      Stamp&quot; </td>
    <td colspan="9" style='border-top: 2pt solid;text-align:right;border-bottom:none;border-left:none;border-right:none;'>STANDARD FORM 269 (7-03) (FOOD STAMP)</td>
  </tr>
  <tr style='mso-height-source:userset;height:7.5pt;'> 
    <td colspan="7" style='border:none;'>report is completed and filed as required be existing regulation (34 C.F.R 256)</td>
    <td colspan="8" style='border:none;'>Exception to SF-269. approved by NARS (11-80)</td>
    <td colspan="9" style='text-align:right;border:none;'>Printed on at</td>
  </tr>
  <tr style='mso-height-source:userset;height:7.5pt;'> 
    <td colspan="15" style='border:none;'>FPRS Electronic Version</td>
    <td colspan="9" style='text-align:right;border:none;'>Page 1 of 1</td>
  </tr>
  <PageBreaks/>
</table>
</xsl:template>

</xsl:stylesheet>