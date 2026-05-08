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

<!--        Row number counter      -->
<xsl:variable name = "showRowNumber" select="count(/Submissions/Submission/SubmissionData/Row[@RowNumber='18a' or @RowNumber='18b' or @RowNumber='18c'])"/>
<xsl:variable name = "showPageNumber">
	<xsl:choose>
		<xsl:when test="$showRowNumber &lt;= 12">1</xsl:when>
		<xsl:otherwise>
			<xsl:value-of select = "floor(($showRowNumber - 12) div 35) + 2" />
		</xsl:otherwise>
	</xsl:choose>
</xsl:variable>
<!--			 printPageBreaks 						-->
<xsl:template name="printPageBreaks">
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
	       <xsl:value-of select="54 * $currPageNumber"/>
	<xsl:text disable-output-escaping="yes">
	       &lt;/x:Row>
	      &lt;/x:RowBreak>
	</xsl:text>
	<xsl:if test="$currPageNumber = $showPageNumber - 1">
		<xsl:text disable-output-escaping="yes">
	     &lt;/x:RowBreaks>
	    &lt;/x:PageBreaks>
		</xsl:text>
	</xsl:if>
	<xsl:if test="$currPageNumber &lt; $showPageNumber - 1">
		<xsl:call-template name="printPageBreaks">
			<xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
		</xsl:call-template>  
	</xsl:if>
</xsl:template>

<!--      main template   			-->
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
	margin:.25in .0in .25in .0in;
	mso-horizontal-page-align:center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:536.5pt}
tr
	{mso-height-source:userset;
	height:16.0pt}
col
	{mso-width-source:userset;
	}
br
	{mso-data-placement:same-cell;}

td
	{font-size:7pt;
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
	      &lt;x:Print>
	       &lt;x:ValidPrinterInfo/>
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showPageNumber != 1">
	<xsl:text disable-output-escaping="yes">
	      	&lt;x:Scale>95&lt;/x:Scale>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>
	
	<xsl:call-template name="printPageBreaks">
		<xsl:with-param name="currPageNumber" select="1"/>
	</xsl:call-template>  
	
	<xsl:text disable-output-escaping="yes">
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
	</xsl:when>
	<xsl:otherwise>
	<xsl:text disable-output-escaping="yes">
	  		&lt;x:FitToPage/>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
	</xsl:otherwise>
	</xsl:choose>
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
	</xsl:text>
	<xsl:choose>
	<xsl:when test="$showPageNumber != 1">
	<xsl:text disable-output-escaping="yes">
	      	&lt;x:Scale>95&lt;/x:Scale>
	       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
	       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
	      &lt;/x:Print>
	      &lt;x:Selected/>
	      &lt;x:DoNotDisplayGridlines/>
	     &lt;/x:WorksheetOptions>
	</xsl:text>
	
	<xsl:call-template name="printPageBreaks">
		<xsl:with-param name="currPageNumber" select="1"/>
	</xsl:call-template>  
	
	<xsl:text disable-output-escaping="yes">
	   &lt;/x:ExcelWorksheet>
	  &lt;/x:ExcelWorksheets>
	 &lt;/x:ExcelWorkbook>
	&lt;/xml&gt;
	&lt;![endif]--&gt;
	</xsl:text>
	</xsl:when>
	<xsl:otherwise>
	<xsl:text disable-output-escaping="yes">
	  		&lt;x:FitToPage/>
	  		&lt;x:Scale>99&lt;/x:Scale>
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
</xsl:otherwise>
</xsl:choose>

</head>

<!--			 main template 					-->
<body link="blue" vlink="purple">
<!--
Row Number: <xsl:value-of select="$showRowNumber"/>
<br/>
Page Number: <xsl:value-of select="$showPageNumber"/>
Row list: 
<xsl:for-each select="$showRowList/row">
<br/>
<xsl:value-of select="position()"/>: <xsl:value-of select="./@RowNumber"/>, <xsl:value-of select="./@LookupId"/>, <xsl:value-of select="./@RowIdentifier"/>
<br/>
</xsl:for-each>
-->	
<table cellspacing="0">
<col style="mso-width-source:userset;width:25pt"/>
<col style="mso-width-source:userset;width:25pt"/>
<col style="mso-width-source:userset;width:25pt"/>
<col style="mso-width-source:userset;width:86.9pt"/>
<col style="mso-width-source:userset;width:61.1pt"/>
<col style="mso-width-source:userset;width:31.9pt"/>
<col style="mso-width-source:userset;width:31.9pt"/>
<col style="mso-width-source:userset;width:26.5pt"/>
<col style="mso-width-source:userset;width:37.2pt"/>
<col style="mso-width-source:userset;width:61.1pt"/>
<col style="mso-width-source:userset;width:63.8pt"/>
<col style="mso-width-source:userset;width:61.1pt"/>

	<xsl:call-template name="printForm">
		<xsl:with-param name="currRowNumber" select="1"/>
		<xsl:with-param name="currPageNumber" select="1"/>
	</xsl:call-template>  
</table>
</body>
</html>
</xsl:template>

<!--			 printFormHead 						-->
<xsl:template name="printFormHead">
  <tr style='mso-height-source:userset;height:11.3pt;font-weight:bold;'> 
    <td colspan="12" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right">FORM APPROVED OMB NO 0584-0009</div>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-top: 2pt solid;vertical-align:middle;text-align:center;font-weight:bold;border-bottom:none;border-left:none;'>
    U.S. DEPARTMENT OF AGRICULTURE    </td>
    <td colspan="2" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;border-bottom:none;'>
    1. PROJECT CODE    </td>
    <td colspan="4" style='border-top: 2pt solid;border-bottom:none;vertical-align:bottom;border-bottom:none;'>
    2. REPORT FOR
    </td>
    <td colspan="2" style='border-top: 2pt solid;vertical-align:bottom;border-bottom:none;border-right:none;'>
    3. REORDER NOTIFICATION</td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='vertical-align:middle;text-align:center;border-top:none;border-bottom:none;border-left:none;'>
    Food and Nutrition Service </td>
    <td colspan="2" style='font-weight:bold;vertical-align:bottom;border-top:none;'>
    &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/></td>
    <td colspan="4" style='mso-number-format:"\@";padding-left:12pt;font-weight:bold;vertical-align:bottom;border-top:none;'>
    <xsl:choose>
    <xsl:when test="/Submissions/Submission/Time/@Level = 'Year'">
    	FY <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
    </xsl:when>
    <xsl:when test="/Submissions/Submission/Time/@Level = 'Quarter'">
    	Quarter <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
    	 FY <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/>
    </xsl:when>
    <xsl:when test="/Submissions/Submission/Time/@Level = 'Month'">
    	<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description"/>
    </xsl:when>
    </xsl:choose>
	</td>
    <td colspan="2" style='text-align:center;vertical-align:bottom;border-top:none;border-right:none;'>
    ___</td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td rowspan="3" colspan="4" style='vertical-align:middle;text-align:center;font-size:11pt;font-weight:bold;border-top:none;border-bottom:none;border-left:none;'>
    FOOD COUPON ACCOUNTABILITY REPORT    </td>
    <td rowspan="2" colspan="4" style='border-bottom:none;vertical-align:bottom;border-bottom:none;'>
    4. NAME AND ADDRESS OF REPORTING<br/> &#160;&#160;&#160;&#160;OFFICE    </td>
    <td colspan="4" style='border-bottom:none;vertical-align:bottom;border-right:none;border-bottom:none;'>
    6. TYPE OF REPORT</td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="4" style='font-size:6pt;vertical-align:bottom;border-right:none;border-top:none;border-bottom:none;'>
    ___ INITIAL SUBMISSION&#160;&#160; ___ RESUBMISSION OF FNS REJECTED REPORT</td>
  </tr>
  <tr style='mso-height-source:userset;height:18pt;'> 
    <td rowspan="3" colspan="4" style='padding-left:12pt;vertical-align:top;border-top:none;border-bottom:none;'>
  	 <b>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
  	 <br/>
  	 <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
  	 <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/> <br/>
	 </b><br/>___ COUPON ISSUER <br/>
	 ___ BULK STORAGE POINT
    </td>
    <td colspan="4" style='font-size:6pt;vertical-align:bottom;border-right:none;border-top:none;'>
    ___ REVISED REPORT (Complete Item 7)
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:30pt;'> 
    <td rowspan="4" colspan="4" style='padding-right:3pt;text-align:left;vertical-align:middle;border-left:none;border-top:none;'>
    <br/>Submit this report within 45 calendar days after the last day of coupon issuance each month, but
    in any event it should be mailed to reach the Food and Nutrition Service by the 15th day of 
    the second month following the last day of coupon issuance for the month.
    </td>
    <td colspan="4" style='vertical-align:bottom;border-right:none;border-top:none;border-bottom:none;'>
    7. REVISED REPORT ONLY: INDICATE AREA(S) OF <br/>
     &#160;&#160;&#160;&#160;CORRECTION AND GIVE NUMBER OF REVISED REPORTS  <br/>
     &#160;&#160;&#160;&#160;SUBMITTED FOR REPORTING MONTH.</td>
  </tr>
  <tr style='mso-height-source:userset;height:10pt;'> 
    <td colspan="4" style='vertical-align:bottom;border-right:none;border-top:none;border-bottom:none;'>
    ___ I - COUPON BOOK INVENTORY SUMMARY</td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='vertical-align:bottom;border-top:none;border-bottom:none;'>5. PROJECT NAME AND LOCATION</td>
    <td colspan="3" style='vertical-align:bottom;border-right:none;border-top:none;border-bottom:none;'>___ II - TRANSFER SUMMARY</td>
    <td rowspan="2" colspan="1" style='font-size:6pt;text-align:center;vertical-align:bottom;border-left:none;border-right:none;border-top:none;'>
    REVISED REPORT NUMBER <br/>
    <span style='text-decoration:underline;font-weight:bold;'>&#160;<xsl:value-of select="/Submissions/Submission/Revision"/>&#160;</span>
	</td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='vertical-align:bottom;border-top:none;'>&#160;</td>
    <td colspan="3" style='vertical-align:bottom;border-right:none;border-top:none;'>___ III - ACTUAL VS. DOCUMENTED ISSUANCE</td>
  </tr>
</xsl:template>

<!--			 printFormFoot 						-->
<xsl:template name="printFormFoot">
	<xsl:param name="currPageNumber"/>
  <tr style='mso-height-source:userset;height:30pt;'> 
    <td colspan="12" style='border-left:none;border-right:none;'>REMARKS
		<br/><b>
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
  <tr style='mso-height-source:userset;height:20pt;'> 
    <td colspan="4" style='border-left:none;'>STAMP/CERTIFY DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="2" style=''>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="6" style='border-right:none;'>LAST UPDATED ON
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="12" style='font-size:6pt;padding-left:2pt;border-left:none;border-right:none;'>
    	THIS REPORT IS REQUIRED BY LAW (P.L. 95-113) FAILURE TO REPORT CAN RESULT IN A FINE OF NOT MORE THAN $1,000 OR
    	IMPRISONMENT FOR NOT MORE THAN 1 YEAR OR BOTH
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:11.0pt;padding:0pt;vertical-align:bottom;'> 
    <td colspan="7" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-250 (06-89) Previous editions obsolete</td>
    <td colspan="5" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
    
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'> 
    <td colspan="7" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="5" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
    Page <xsl:value-of select="$currPageNumber"/> of <xsl:value-of select="$showPageNumber"/>
    </td>
  </tr>
</xsl:template>

<!--			 printFormSectionIRow 						-->
<xsl:template name="printFormSectionIRow">
	<xsl:param name="currRowNumber"/>
	<xsl:param name="calculatedFlag"/>

    <td colspan="1">
		<xsl:choose>
		<xsl:when test=	"$calculatedFlag!=1">
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:when>
	    <xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
	    </xsl:choose>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="2">
		<xsl:choose>
		<xsl:when test=	"$calculatedFlag!=1">
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:when>
	    <xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
	    </xsl:choose>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="2">
		<xsl:choose>
		<xsl:when test=	"$calculatedFlag!=1">
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:when>
	    <xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
	    </xsl:choose>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:choose>
		<xsl:when test=	"$calculatedFlag!=1">
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:when>
	    <xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
	    </xsl:choose>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:choose>
		<xsl:when test=	"$calculatedFlag!=1">
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'color:blue;font-weight:bold;text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:when>
	    <xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
	    </xsl:choose>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:choose>
		<xsl:when test=	"$calculatedFlag!=1">
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'color:blue;font-weight:bold;text-align:right;border-right:none;'" />
	    	</xsl:attribute>
	    </xsl:when>
	    <xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;border-right:none;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
	    </xsl:choose>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
    </td>

</xsl:template>

<!--			 printFormSectionI 						-->
<xsl:template name="printFormSectionI">
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td rowspan="2" colspan="4" style='font-weight:bold;vertical-align:middle;border-left:none;'>I - COUPON BOOK INVENTORY SUMMARY</td>
    <td colspan="8" style='text-align:center;border-right:none;'>NUMBER OF BOOKS</td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="1" style='text-align:center;mso-number-format:"\@";'>$2.00</td>
    <td colspan="2" style='text-align:center;mso-number-format:"\@";'>$7.00</td>
    <td colspan="2" style='text-align:center;mso-number-format:"\@";'>$10.00</td>
    <td colspan="1" style='text-align:center;mso-number-format:"\@";'>$40.00</td>
    <td colspan="1" style='text-align:center;mso-number-format:"\@";'>$50.00</td>
    <td colspan="1" style='text-align:center;border-right:none;mso-number-format:"\@";'>$65.00</td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>8. Beginning inventory <I>(Line 15 of previous 250)</I></td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'8'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>8A. Beginning inventory adjusted</td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'8A'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>9. Shipments received from FNS <I>(USDA)</I></td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'9'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>10. Returned to inventory <I>(Coupon issuer only)</I></td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'10'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>11. Total transferred in <I>(from item 18(a))</I></td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'11'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>12. Total transferred out <I>(from item 18(b))</I></td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'12'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>13. Credits to</td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'13'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>14. Total available <I>(8+9+10+11) minus (12+13)</I></td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'14'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>15. Ending inventory <I>(Actual physical count)</I></td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'15'"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='border-left:none;'>16. Inventory difference</td>
	<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'16'"/>
    	<xsl:with-param name="calculatedFlag" select="1"/>
    </xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='font-weight:bold;text-align:right;border-left:none;'>BOOK VALUE</td>
    <td colspan="1" style='text-align:center;'>X $2.00</td>
    <td colspan="2" style='text-align:center;'>X $7.00</td>
    <td colspan="2" style='text-align:center;'>X $10.00</td>
    <td colspan="1" style='text-align:center;'>X $40.00</td>
    <td colspan="1" style='text-align:center;'>X $50.00</td>
    <td colspan="1" style='text-align:center;border-right:none;'>X $65.00</td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="4" style='text-align:left;border-left:none;'>17. Value of coupon book difference</td>
    <td colspan="1" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td colspan="2" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/></td>
    <td colspan="2" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/></td>
    <td colspan="1" style='text-align:right;border-right:none;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='17']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/></td>
  </tr>
</xsl:template>

<!--			 printFormSectionII 						-->
<xsl:template name="printFormSectionII">
	<xsl:param name="currRowNumber"/>
	<xsl:param name="currShowRowNumber"/> 

  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="12" style='font-weight:bold;border-left:none;border-right:none;'>II - TRANSFER SUMMARY</td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="3" style='border-left:none;'>18. "X" One</td>
    <td rowspan="2" colspan="1" style='text-align:center;vertical-align:bottom;'>PROJECT CODE</td>
    <td colspan="7" style='text-align:center;border-right:none;'>NUMBER OF BOOKS</td>
  </tr>
  <tr style='mso-height-source:userset;height:16pt;'> 
    <td colspan="1" style='font-size:5pt;padding-left:0pt;text-align:center;border-left:none;'>IN FROM (A)</td>
    <td colspan="1" style='font-size:5pt;padding-left:0pt;text-align:center;'>OUT TO (B)</td>
    <td colspan="1" style='font-size:5pt;padding-left:0pt;text-align:center;'>TO ABN (C)</td>
    <td colspan="1" style='text-align:center;mso-number-format:"\@";'>$2.00</td>
    <td colspan="2" style='text-align:center;mso-number-format:"\@";'>$7.00</td>
    <td colspan="2" style='text-align:center;mso-number-format:"\@";'>$10.00</td>
    <td colspan="1" style='text-align:center;mso-number-format:"\@";'>$40.00</td>
    <td colspan="1" style='text-align:center;mso-number-format:"\@";'>$50.00</td>
    <td colspan="1" style='text-align:center;border-right:none;mso-number-format:"\@";'>$65.00</td>
  </tr>

	<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber='18a' or @RowNumber='18b' or @RowNumber='18c']">
	<xsl:variable name="rowPosition" select="position()"/>
		<xsl:if test="($rowPosition &lt;= $showRowNumber) and ($rowPosition >= $currRowNumber) and ($rowPosition &lt; ($currRowNumber + $currShowRowNumber))">
			  <xsl:variable name="RowNumber" select="./@RowNumber"/>
			  <xsl:variable name="LookupId" select="./@LookupId"/>
			  <xsl:variable name="RowIdentifier" select="./@RowIdentifier"/>

			  <tr style='mso-height-source:userset;height:13pt;'> 
			    <td colspan="1" style='text-align:center;border-left:none;'>
			    <xsl:choose>
			    	<xsl:when test="$RowNumber='18a'">
			    		<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>
			    	</xsl:when>
			    	<xsl:otherwise>
			    		__
			    	</xsl:otherwise>
			    </xsl:choose>
			    </td>
			    <td colspan="1" style='text-align:center;'>
			    <xsl:choose>
			    	<xsl:when test="$RowNumber='18b'">
			    		<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>
			    	</xsl:when>
			    	<xsl:otherwise>
			    		__
			    	</xsl:otherwise>
			    </xsl:choose>
			    </td>
			    <td colspan="1" style='text-align:center;'>
			    <xsl:choose>
			    	<xsl:when test="$RowNumber='18c'">
			    		<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>
			    	</xsl:when>
			    	<xsl:otherwise>
			    		__
			    	</xsl:otherwise>
			    </xsl:choose>
			    </td>
			    <td colspan="1" style='mso-number-format:"\@";font-weight:bold;text-align:left;'>
					<xsl:value-of select="$LookupId"/>
				</td>
			    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;'>
					<xsl:value-of select="format-number(./Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
				</td>
			    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;'>
					<xsl:value-of select="format-number(./Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
				</td>
			    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;'>
					<xsl:value-of select="format-number(./Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
				</td>
			    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;'>
					<xsl:value-of select="format-number(./Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
				</td>
			    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;'>
					<xsl:value-of select="format-number(./Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
			    </td>
			    <td colspan="1" style='color:blue;font-weight:bold;text-align:right;border-right:none;'>
					<xsl:value-of select="format-number(./Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
				</td>
			  </tr>
		</xsl:if>
	</xsl:for-each>
	<xsl:call-template name="printFormSectionIIBlankRows">
    	<xsl:with-param name="blankRowNumber" select="$currRowNumber + $currShowRowNumber - 1 - $showRowNumber"/>
    </xsl:call-template>
</xsl:template>

<!--			 printFormSectionIIBlankRows 						-->
<xsl:template name="printFormSectionIIBlankRows">
	<xsl:param name="blankRowNumber"/>
	<xsl:if test="$blankRowNumber > 0">
	  <tr style='mso-height-source:userset;height:13pt;'> 
	    <td colspan="1" style='text-align:center;border-left:none;'>__</td>
	    <td colspan="1" style='text-align:center;'>__</td>
	    <td colspan="1" style='text-align:center;'>__</td>
	    <td colspan="1" style='text-align:right;'>&#160;</td>
	    <td colspan="1" style='text-align:right;'>&#160;</td>
	    <td colspan="2" style='text-align:right;'>&#160;</td>
	    <td colspan="2" style='text-align:right;'>&#160;</td>
	    <td colspan="1" style='text-align:right;'>&#160;</td>
	    <td colspan="1" style='text-align:right;'>&#160;</td>
	    <td colspan="1" style='text-align:right;border-right:none;'>&#160;</td>
	  </tr>

		<xsl:call-template name="printFormSectionIIBlankRows">
	    	<xsl:with-param name="blankRowNumber" select="$blankRowNumber - 1"/>
	    </xsl:call-template>
	</xsl:if>
</xsl:template>

<!--			 printFormSectionIII 						-->
<xsl:template name="printFormSectionIII">
  <!--CR3464; Changed By: EWu; Purpose: Section III on the Excel report for FNS-250; List of other components affected: form250_v199810.xsl,form250_v198906.xsl-->
  <!--<tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="6" style='font-weight:bold;border-left:none;'>III - ACTUAL VS. DOCUMENTED ISSUANCE SUMMARY 
    <span style='font-size:6pt;'>(coupon issuer only)</span></td>
    <td colspan="6" style='font-weight:bold;border-right:none;'>IV - CERTIFICATION</td>
  </tr>-->
  <tr style='mso-height-source:userset;height:18pt;'>
    <td colspan="6" style='font-weight:bold;border-left:none;'>
      III - ACTUAL VS. DOCUMENTED ISSUANCE SUMMARY
      <span style='font-size:6pt;'>(coupon issuer only)</span>
    </td>
    <td colspan="6" style='font-weight:bold;border-right:none;'>IV - CERTIFICATION</td>
  </tr>
  <tr style='mso-height-source:userset;height:17pt;'> 
    <td colspan="6" style='vertical-align:middle;text-align:center;font-weight:bold;border-left:none;'>ACTUAL ISSUANCE</td>
    <td rowspan="2" colspan="6" style='vertical-align:justify;border-right:none;'><I>
    	I CERTIFY, under penalty of law, that (1)all items are accurate and true to the best
    	of my knowledge; (2) this report accurately reflects issuance activity for the month;
    	and (3) the number of books reported as "Ending Inventory" was determined by 
    	actual physical count, in accordance with FNS instructions.
    </I></td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'> 
    <td colspan="4" style='vertical-align:middle;border-left:none;'>19. Total value of coupon books issued <br/>
    &#160;&#160;&#160;&#160;&#160;&#160;<I>(Totals from item 17)</I></td>
    <td colspan="2" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='19']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'> 
    <td colspan="4" style='vertical-align:middle;border-left:none;'>20. Value of mail issuance replacements</td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='20']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td rowspan="2" colspan="2" style='text-align:left;'>
    DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate"/>
    	 </span>
    </td>
    <td rowspan="2" colspan="4" style='text-align:left;border-right:none;'>SIGNATURE AND TITLE OF REPORTING OFFICE OFFICIAL
    &#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'> 
    <td colspan="4" style='vertical-align:middle;border-left:none;'>21. Net value of coupons issued <br/>
    &#160;&#160;&#160;&#160;&#160;&#160;<I>(Total of line 19 minus line 20)</I></td>
    <td colspan="2" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='21']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  </tr>
  <tr style='mso-height-source:userset;height:13pt;'> 
    <td colspan="6" style='font-weight:bold;text-align:center;vertical-align:middle;border-left:none;'>DOCUMENTED ISSUANCE</td>
    <td colspan="6" style='text-align:left;border-right:none;'>
    	<I>I CERTIFY, that this report accurately represents coupon issuance for the report month.</I>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'> 
    <td colspan="4" style='vertical-align:middle;border-left:none;'>22. Total value of coupons issued based on <br/>
    &#160;&#160;&#160;&#160;&#160;&#160;documents <I>(ATP or HIR Cards)</I></td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='22']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
    <td rowspan="2" colspan="2" style='text-align:left;'>
    DATE    	
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/SignDate/@SignedOn"/>
    	 </span>
</td>
    <td rowspan="2" colspan="4" style='text-align:left;border-right:none;'>
    SIGNATURE AND TITLE OF STATE AGENCY OFFICIAL
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/Signed/@SignedBy"/>
    	 </span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:20pt;'> 
    <td colspan="4" style='vertical-align:middle;border-left:none;'>23. Total value of issuance difference <br/>
    &#160;&#160;&#160;&#160;&#160;&#160;<I>(Total of line 21 minus line 22)</I></td>
    <td colspan="2" style='text-align:right;mso-number-format:"_\(\0022$\0022* \#\,\#\#0_\)\;_\(\0022$\0022* \\\(\#\,\#\#0\\\)\;_\(\0022$\0022* \0022-\0022_\)\;_\(\@_\)";'>
    $<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='23']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/></td>
  </tr>
</xsl:template>

<!--			 printForm 						-->
<xsl:template name="printForm">
	<xsl:param name="currRowNumber"/>
	<xsl:param name="currPageNumber"/>
	<xsl:if test ="$currPageNumber&lt;=$showPageNumber">
		<xsl:call-template name="printFormHead"/>
		<xsl:choose>
		<xsl:when test="$currPageNumber=1">
			<tr style="mso-height-source:userset;height:2pt;">
				<td colspan="12" style="border:none;"></td>
			</tr>
			<xsl:call-template name="printFormSectionI"/>
			<xsl:call-template name="printFormSectionII">
	        	<xsl:with-param name="currRowNumber" select="$currRowNumber"/>
	        	<xsl:with-param name="currShowRowNumber" select="12"/> 
	        </xsl:call-template>
			<xsl:call-template name="printFormSectionIII"/>
		</xsl:when>
		<xsl:otherwise>
			<xsl:call-template name="printFormSectionII">
	        	<xsl:with-param name="currRowNumber" select="$currRowNumber"/>
	        	<xsl:with-param name="currShowRowNumber" select="35"/>  
	        </xsl:call-template>
		</xsl:otherwise>
		</xsl:choose>

		<xsl:call-template name="printFormFoot">
			<xsl:with-param name="currPageNumber" select="$currPageNumber"/>
		</xsl:call-template>  

		<xsl:if test="$currPageNumber!=$showPageNumber">
			<PageBreaks/>
			<tr style="mso-height-source:userset;height:2pt;page-break-before: always; ">
				<td colspan="12" style="border:none;"></td>
			</tr>
		</xsl:if>

		<xsl:choose>
		<xsl:when test="$currPageNumber=1">
			<xsl:call-template name="printForm">
			   <xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
	     	   <xsl:with-param name="currRowNumber" select="$currRowNumber + 12"/>  
			</xsl:call-template>  
		</xsl:when>
		<xsl:otherwise>
			<xsl:call-template name="printForm">
			   <xsl:with-param name="currPageNumber" select="$currPageNumber + 1"/>
	     	   <xsl:with-param name="currRowNumber" select="$currRowNumber + 35"/>  
			</xsl:call-template>  
		</xsl:otherwise>
		</xsl:choose>
	</xsl:if>
</xsl:template>

</xsl:stylesheet>