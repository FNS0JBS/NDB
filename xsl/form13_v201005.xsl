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
<xsl:variable name = "showColNumber">20</xsl:variable> 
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
	margin:.25in .25in .25in .25in;
	mso-horizontal-page-align:center;
	mso-header-margin:.25in;
	mso-footer-margin:.25in;
	mso-page-orientation:portrait;}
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
<col style="mso-width-source:userset;width:105.5pt"/>
<col style="mso-width-source:userset;width:165.0pt"/>
<col style="mso-width-source:userset;width:165.0pt"/>
<col style="mso-width-source:userset;width:106.5pt"/>

  <!--CR 30334 Release 6.18 : RChandrawat on 2016/06/29-->
  <tr style='mso-height-source:userset;height:18pt;'> 
    <td colspan="4" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right"> <!--FORM APPROVED OMB 0584-0075-->
      <br>
        <!--Expiration Date: 02/08/2014-->
      </br>
      </div>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:24.0pt;'>
    <td colspan="4" style='border-left:none;border-right:none;border-bottom:none;border-top: 2pt solid;'> 
      <div align="center"><b>U.S. DEPARTMENT OF AGRICULTURE</b></div>
      <div align="center">FOOD AND NUTRITION SERVICE</div>
    </td>
  </tr>
 
  <tr style='mso-height-source:userset;height:36.0pt;font-weight:bold;'> 
    <td colspan="4" style='vertical-align:middle;font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'> 
      <div align="center">ANNUAL REPORT OF STATE REVENUE MATCHING</div>
    </td>
  </tr>
<!-- Commented out below block as per the request#88509-->
	<!--Rel8.24 User Story: 88518, PDCR#88509:FNS-13 Instructions, Excel, and Workflow Updates-->
  <!--<tr style='mso-height-source:userset;height:15.75pt;font-weight:bold;'>
    <td colspan="4" style='vertical-align:middle;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      <div align="center">See Instructions on Reverse</div>
    </td>
  </tr>-->
	<!-- Made changes to the below block as per the request#88509-->
  <!--Rel8.24 User Story: 88518, PDCR#88509:FNS-13 Instructions, Excel, and Workflow Updates-->
  <tr style='mso-height-source:userset;height:35.0pt;'> 
    <td colspan="4" style='border-left:none;border-right:none;border-top:none;border-bottom: 1.2pt solid;'> 
      <div align="center"><!--Submit original to the Regional Administrator, Food and Nutrition Service. Retain one copy.-->Report the amount of funds from State revenues used specifically by the State for school nutrition program purposes (NSLP, SBP, and SMP in schools) as defined in the NSLP regulations 7 CFR 210.17 which meet the State Revenue Matching Requirement. Report must be submitted within 120 days after the end of each school year.
		  <!--by October 31.--></div>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:48.0pt;'> 
    <td colspan="4" style='border-left:none;border-right:none;'>
		According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information unless
		it displays a valid OMB control number. The valid OMB control number for this information collection is 0584-0594 (formerly known as 0584-0075).
		The time required to complete this information collection is estimated to average 8 hours per response, including the time for reviewing
		instructions, searching existing data sources, gathering and maintaining the data needed, and completing and reviewing the collection of information.
	</td>
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="1" style='border-left:none;border-bottom:none'>1. STATE</td>
    <td colspan="1" style='border-bottom:none'> 2A. STATE AGENCY</td>
    <td colspan="1" style='border-bottom:none'>3. REPORT FOR SCHOOL YEAR ENDING</td>
    <td colspan="1" style='border-bottom:none;border-right:none;'>4. FINAL REPORT&#160;&#160;("X" One)</td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="1" style='border-left:none;border-top:none;border-bottom:none;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/></td>
    <td colspan="1" style='border-top:none;border-bottom:none;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Name"/></td>
    <!--CR3503; Changed By: EWu; Purpose: Final checkbox checked based on Submission Type; List of other components affected:form13_v201005.xsl,form13_v199805.xsl,form13_v199704.xsl,form13_v199203.xsl,form13_v198306.xsl,form269S_v198804a.xsl,form269S_v198804.xsl,form269L_v198804.xsl,form269WIC_v197607.xsl,form269FS_v200307.xsl,form269FS_v199309.xsl,form269FS_v199209.xsl,form269FS_v199109.xsl,form269FS_v198912.xsl,form269FS_v198809.xsl,form269CN_v199004.xsl,form269CN_v198910.xsl,form269SAE_v199004.xsl,form667_v200807.xsl,form667_v199302.xsl,form667_v198911.xsl,form665_v199611.xsl,form665_v199504.xsl,form665_v198908.xsl,form777_v200905.xsl,form777SAE_v200905.xsl,form778_v200810.xsl-->
    <!--<td colspan="1" style='border-top:none;border-bottom:none;font-weight:bold;'>&#160;&#160;&#160;&#160;June 30, <xsl:value-of select="/Submissions/Submission/OnCYMonth/@FiscalYear"/></td>-->
    <td colspan="1" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;&#160;<b>June 30</b>, FY <b><xsl:value-of select="/Submissions/Submission/OnCYMonth/@FiscalYear"/></b>
    </td>
    
    <td colspan="1" style='border-top:none;border-bottom:none;border-right:none;'>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="1" style='border-top:none;border-left:none;border-bottom:none;'></td>
    <td colspan="1" style='border-bottom:none;'>2B. AGENCY CODE (7 Digits)</td>
    <!--CR3503; Changed By: EWu; Purpose: Final checkbox checked based on Submission Type; List of other components affected:form13_v201005.xsl,form13_v199805.xsl,form13_v199704.xsl,form13_v199203.xsl,form13_v198306.xsl,form269S_v198804a.xsl,form269S_v198804.xsl,form269L_v198804.xsl,form269WIC_v197607.xsl,form269FS_v200307.xsl,form269FS_v199309.xsl,form269FS_v199209.xsl,form269FS_v199109.xsl,form269FS_v198912.xsl,form269FS_v198809.xsl,form269CN_v199004.xsl,form269CN_v198910.xsl,form269SAE_v199004.xsl,form667_v200807.xsl,form667_v199302.xsl,form667_v198911.xsl,form665_v199611.xsl,form665_v199504.xsl,form665_v198908.xsl,form777_v200905.xsl,form777SAE_v200905.xsl,form778_v200810.xsl-->
    <!--<td colspan="1" style='border-top:none;border-bottom:none;'>&#160;&#160;&#160;&#160;<b><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></b>, Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b></td>-->
    <td colspan="1" style='border-top:none;border-bottom:none;'>
      &#160;&#160;&#160;&#160;<b>
        <xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/>
      </b>, Revision <b>
        <xsl:value-of select="/Submissions/Submission/Revision"/>
      </b>
      of <b>
        <xsl:value-of select="/Submissions/Submission/TotalRevision"/>
      </b>
    </td>

    <!--CR3503; Changed By: EWu; Purpose: Final checkbox checked based on Submission Type; List of other components affected:form13_v201005.xsl,form13_v199805.xsl,form13_v199704.xsl,form13_v199203.xsl,form13_v198306.xsl,form269S_v198804a.xsl,form269S_v198804.xsl,form269L_v198804.xsl,form269WIC_v197607.xsl,form269FS_v200307.xsl,form269FS_v199309.xsl,form269FS_v199209.xsl,form269FS_v199109.xsl,form269FS_v198912.xsl,form269FS_v198809.xsl,form269CN_v199004.xsl,form269CN_v198910.xsl,form269SAE_v199004.xsl,form667_v200807.xsl,form667_v199302.xsl,form667_v198911.xsl,form665_v199611.xsl,form665_v199504.xsl,form665_v198908.xsl,form777_v200905.xsl,form777SAE_v200905.xsl,form778_v200810.xsl-->
    <!--<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;'>
     <xsl:if test="/Submissions/Submission/IsFinal=1">&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span> YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ NO
     </xsl:if>
     <xsl:if test="/Submissions/Submission/IsFinal=0">&#160;&#160;&#160;___ YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>  NO
     </xsl:if>
    </td>-->
    <td colspan="1" style='border-top:none;border-bottom:none;border-right:none;'>
      <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Final'">
        &#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;&#160;X&#160;&#160;</span> YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160; ___ NO
      </xsl:if>
      <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Annual'">
        &#160;&#160;&#160;___ YES &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'> &#160;&#160;X&#160;&#160;</span>  NO
      </xsl:if>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="1" style='border-top:none;border-left:none;'></td>
    <td colspan="1" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/></td>
    <td colspan="1" style='border-top:none;'></td>
    <td colspan="1" style='border-top:none;border-right:none;'></td>
  </tr>

   <tr style='mso-height-source:userset;height:22.0pt;'>
    <td colspan="2" style='text-align:center;vertical-align:bottom;border-bottom:none;border-left:none;border-right:none;font-size:9pt;font-weight:bold;'>NON-FEDERAL REVENUES</td>
    <td colspan="2" style='border-left:0.5pt dashed;border-bottom:none;border-right:none;'>5. STATE REVENUES TO BE COUNTED TOWARD<br/>
    &#160;&#160;&#160; THE STATE REVENUE MATCHING REQUIREMENT</td>    
  </tr>
  
   <tr style='mso-height-source:userset;height:24.0pt;'>
    <td colspan="2" style='border-top:none;border-left:none;border-right:none;font-style:italic;'>(NOTE: Do not enter cents in item 5. All amounts 
    must be rounded to nearest whole dollars.)</td>
    <td colspan="1" style='border-top:none;border-left:0.5pt dashed;border-right:none;'></td>
    <td colspan="1" style='color:blue;border-top:none;border-left:none;border-right:none;text-align:right;vertical-align:bottom;font-weight:bold;'>
       <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/> 
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:450.0pt;'> 
    <td colspan="4" style='border-left:none;border-right:none;'>
     6. REMARKS<br/><xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowNumber='5']/Column[@ColumnOrder='2']/@TextValue"/>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="4" style='border-bottom:none;border-left:none;border-right:none;'>
     7. CERTIFICATION
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="4" style='border-top:none;order-bottom:none;border-left:none;border-right:none;'>
     &#160;&#160;&#160;&#160;I certify that this report is true and correct to the best of my knowledge and belief.
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:28.0pt;'> 
    <td colspan="2" style='border-left:none;'>8. SIGNATURE</td>
    <td colspan="1" style=''>9. TITLE</td>
    <td colspan="1" style='border-right:none;'>10. DATE SIGNED<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;
    	<xsl:value-of select="/Submissions/Submission/SignDate"/>
    	</span></td>
  </tr>
 
  <tr style='mso-height-source:userset;height:28.3pt;'> 
    <td colspan="2" style='border-left:none;border-bottom: 2pt solid;'>STAMP/CERTIFY DATE
        <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>    
    </td>
    <td colspan="1" style='border-bottom: 2pt solid;'>LAST UPDATED BY
        <br/><span style='text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	</span>
    </td>
    <td colspan="1" style='border-right:none;border-bottom: 2pt solid;'>LAST UPDATED ON
        <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:11.2pt;'> 
    <td colspan="2" style='vertical-align:justify;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-13 (05-10) Previous Editions are Obsolete</td>
    <td colspan="1" style='font-size:7pt;text-align:center;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
    	</td>
    <td colspan="1" style='text-align:right;vertical-align:justify;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 
     </td>
  </tr>

  <tr style='mso-height-source:userset;height:10.2pt;'> 
    <td colspan="1" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
    <td colspan="2" style='font-size:7pt;text-align:left;border-bottom:none;'>
      No further monies or other benefits may be paid out under these programs unless this report
    </td>    
    <td colspan="1" style='text-align:right;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>
  <tr style='mso-height-source:userset;height:23.2pt;page-break-after: always; '>
    <td colspan="1" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'> </td>    
    <td colspan="2" style='font-size:7pt;text-align:left;border-top:none;'>
      is completed and filed as required by existing regulations (7 CFR - 210).
    </td>
    <td colspan="1" style='text-align:center;font-size:18pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none;border-right:none;'>SBU</td>
  </tr>

    
</table>

</body>
</html>

</xsl:template>
</xsl:stylesheet>