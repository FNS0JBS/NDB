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
<xsl:variable name ="showFYQ"><xsl:value-of select="/Submissions/Submission/OnCYMonth/@FiscalQuarter"/></xsl:variable> 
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
	margin:.75in .5in .25in .5in;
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
	<col style="mso-width-source:userset;width:96.7pt"/>
	<col style="mso-width-source:userset;width:39.5pt"/>
	<col style="mso-width-source:userset;width:135.5pt"/>
	<col style="mso-width-source:userset;width:42.4pt"/>
	<col style="mso-width-source:userset;width:128.5pt"/>
	<col style="mso-width-source:userset;width:93.9pt"/>
	
<tr style='mso-height-source:userset;height:10.0pt;'> 
	<td colspan="6" style='border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-size:6.0pt;font-weight:bold;vertical-align:justify;'> 
	FORM APPROVED OMB NO. 0584-0383
	</td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
	<td colspan="6" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;font-size:8pt;text-align:center;vertical-align:top;'> 
	UNITED STATES DEPARTMENT OF AGRICULTURE
	</td>
</tr>
<tr style='mso-height-source:userset;height:12.0pt;'> 
	<td colspan="6" style='border-bottom:none;border-left:none;border-right:none;border-top:none;font-size:7pt;text-align:center;'> 
	Food and Nutrition Service
	</td>
</tr>
<tr style='mso-height-source:userset;height:35.0pt;'> 
	<td colspan="6" style='text-align:center;font-size:10.0pt;font-weight:bold;border-top:none;border-bottom:none;border-right:none;border-left:none;'> 
	SUPPLEMENT TO FINANCIAL STATUS REPORT<BR/>
	ADMINISTRATIVE COSTS IN NUTRITION EDUCATION AND TRAINING PROGRAM 
	</td>
</tr>
<tr style='mso-height-source:userset;height:70.0pt;'> 
	<td colspan="6" style='text-align:justify;border-top: 1.2pt solid;font-weight:bold;border-right:none;border-left:none;vertical-align:top;'> 
	According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of information unless
	it displays a valid OMB Control Number. The valid OMB Control Number for this information collection is 0584 - 0383. The
	time required to complete this information collection is estimated to average 15 minutes per response, including the time to
	review instructions, search existing data resources, gather the data needed, and complete and review the information collection.
	Send comments regarding this burden estimate or any other aspect of the collection of information, including suggestions for reducing 
	this burden to Department of Agriculture, Clearance Officer, OIRM, AG Box 7630, Washington, D.C. 20250.
	</td>
</tr>
<tr style='mso-height-source:userset;height:17.0pt;'> 
	<td colspan="1" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>1.&#160;ID NUMBER
	</td>
	<td colspan="4" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>2.&#160;STATE AGENCY
	</td>
	<td colspan="1" style='text-align:left;border-top:none;border-left:none;border-bottom:none;border-right:none;vertical-align:top;'>3.&#160;FINAL REPORT
	</td>
</tr>
<tr style='mso-height-source:userset;height:22.0pt;'>
	<td colspan="1" style='text-align:left;border-top:none;border-left:none;vertical-align:top;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>
	</td>
	<td colspan="4" style='text-align:left;border-top:none;border-left:none;vertical-align:top;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
	</td>
  <!--CR3503; Changed By: EWu; Purpose: Final checkbox checked based on Submission Type; List of other components affected:form13_v201005.xsl,form13_v199805.xsl,form13_v199704.xsl,form13_v199203.xsl,form13_v198306.xsl,form269S_v198804a.xsl,form269S_v198804.xsl,form269L_v198804.xsl,form269WIC_v197607.xsl,form269FS_v200307.xsl,form269FS_v199309.xsl,form269FS_v199209.xsl,form269FS_v199109.xsl,form269FS_v198912.xsl,form269FS_v198809.xsl,form269CN_v199004.xsl,form269CN_v198910.xsl,form269SAE_v199004.xsl,form667_v200807.xsl,form667_v199302.xsl,form667_v198911.xsl,form665_v199611.xsl,form665_v199504.xsl,form665_v198908.xsl,form777_v200905.xsl,form777SAE_v200905.xsl,form778_v200810.xsl-->
  <!--<td colspan="1" style='text-align:left;border-top:none;vertical-align:top;border-right:none;font-weight:bold;'>
		<xsl:if test="/Submissions/Submission/IsFinal=1">
		&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ &#160;NO
		</xsl:if>
		<xsl:if test="/Submissions/Submission/IsFinal=0">
		&#160;&#160;&#160;&#160;__&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
		</xsl:if>	
	</td>-->
  <td colspan="1" style='text-align:left;border-top:none;vertical-align:top;border-right:none;font-weight:bold;'>
    <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName='Final'">
      &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ &#160;NO
    </xsl:if>
    <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeName!='Final'">
      &#160;&#160;&#160;&#160;__&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
    </xsl:if>
  </td>
</tr>
<tr style='mso-height-source:userset;height:17.0pt;'>
	<td colspan="3" style='text-align:center;border-left:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>4.&#160;FUNDING / GRANT PERIOD</td>
	<td colspan="3" style='text-align:center;border-left:none;border-right:none;border-bottom:none;font-size:8.0pt;font-weight:bold;vertical-align:middle;'>5.&#160;PERIOD COVERED BY THIS REPORT</td>
</tr>
<tr style='mso-height-source:userset;height:38pt;'>
	<td colspan="3" style='text-align:center;border-bottom:none;border-left:none;vertical-align:middle;'>
	GY <b><xsl:value-of select="/Submissions/Submission/ForCYMonth/@FiscalYear"/></b>
	</td>
	<td colspan="3" style='text-align:center;border-bottom:none;border-right:none;vertical-align:middle;'>
	Quarter <b>
    <xsl:choose>
        <xsl:when test="(/Submissions/Submission/OnCYMonth/@FiscalYear) > (/Submissions/Submission/ForCYMonth/@FiscalYear)">
			<xsl:value-of select="(/Submissions/Submission/OnCYMonth/@FiscalQuarter)+(/Submissions/Submission/ForCYMonth/@FiscalQuarter)"/>
		</xsl:when>
		<xsl:otherwise>
			<xsl:value-of select="/Submissions/Submission/OnCYMonth/@FiscalQuarter"/>
		</xsl:otherwise>
   </xsl:choose>
     </b>, GY <b><xsl:value-of select="/Submissions/Submission/ForCYMonth/@FiscalYear"/></b>,
   	<b><xsl:value-of select="/Submissions/Submission/SubmissionType/@Description"/></b>,
     Revision <b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
    <!--CR3503; Changed By: EWu; Purpose: Final checkbox checked based on Submission Type; List of other components affected:form13_v201005.xsl,form13_v199805.xsl,form13_v199704.xsl,form13_v199203.xsl,form13_v198306.xsl,form269S_v198804a.xsl,form269S_v198804.xsl,form269L_v198804.xsl,form269WIC_v197607.xsl,form269FS_v200307.xsl,form269FS_v199309.xsl,form269FS_v199209.xsl,form269FS_v199109.xsl,form269FS_v198912.xsl,form269FS_v198809.xsl,form269CN_v199004.xsl,form269CN_v198910.xsl,form269SAE_v199004.xsl,form667_v200807.xsl,form667_v199302.xsl,form667_v198911.xsl,form665_v199611.xsl,form665_v199504.xsl,form665_v198908.xsl,form777_v200905.xsl,form777SAE_v200905.xsl,form778_v200810.xsl-->
    of <b><xsl:value-of select="/Submissions/Submission/TotalRevision"/></b>
    </td>
</tr>



<tr style='mso-height-source:userset;height:17.0pt;'>
	<td colspan="6" style='text-align:center;font-size:8.0pt;font-weight:bold;vertical-align:middle;border-right:none;border-left:none;'>6.&#160;STATUS OF FUNDS (CUMULATIVE):</td>
</tr>
<tr style='mso-height-source:userset;height:40.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:center;font-weight:bold;border-left:none;border-bottom:none;font-size:9.0pt;'>Transactions</td>
	<td colspan="2" style='vertical-align:middle;text-align:center;border-right:none;font-weight:bold;font-size:9.0pt;'>Administrative Costs</td>
</tr>
<tr style='mso-height-source:userset;height:45.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:left;border-left:none;font-size:9.0pt;'>a.&#160;Net cash outlays</td>
	<td colspan="2" style='vertical-align:middle;text-align:right;border-right:none;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='A']/Column/@Value,'#,##0','number')"/>
	</td> 
</tr>
<tr style='mso-height-source:userset;height:45.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:left;border-left:none;font-size:9.0pt;'>b.&#160;State agency share of net cash outlays</td>
	<td colspan="2" style='vertical-align:middle;text-align:right;border-right:none;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='B']/Column/@Value,'#,##0','number')"/>
	</td> 
</tr>
<tr style='mso-height-source:userset;height:45.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:left;border-left:none;font-size:9.0pt;'>c.&#160;Federal share of net cash outlays (Line a minus line b)</td>
	<td colspan="2" style='vertical-align:middle;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='C']/Column/@Value,'#,##0','number')"/>
	</td> 
</tr>
<tr style='mso-height-source:userset;height:45.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:left;border-left:none;font-size:9.0pt;'>d.&#160;Total unliquidated obligations</td>
	<td colspan="2" style='vertical-align:middle;text-align:right;border-right:none;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='D']/Column/@Value,'#,##0','number')"/>
	</td> 
</tr>
<tr style='mso-height-source:userset;height:45.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:left;border-left:none;font-size:9.0pt;'>e.&#160;State agency share of unliquidated obligations</td>
	<td colspan="2" style='vertical-align:middle;text-align:right;border-right:none;font-weight:bold;color:blue;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='E']/Column/@Value,'#,##0','number')"/>
	</td> 
</tr>
<tr style='mso-height-source:userset;height:45.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:left;border-left:none;font-size:9.0pt;'>f.&#160;Federal share of unliquidated obligations<br/>
	&#160;&#160;&#160;(Line d minus line e)</td>
	<td colspan="2" style='vertical-align:middle;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='F']/Column/@Value,'#,##0','number')"/>
	</td> 
</tr>
<tr style='mso-height-source:userset;height:45.0pt;'>
	<td colspan="4" style='vertical-align:middle;text-align:left;border-left:none;font-size:9.0pt;'>g.&#160;Total federal share (Sum of line c and f)</td>
	<td colspan="2" style='vertical-align:middle;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='G']/Column/@Value,'#,##0','number')"/>
	</td> 
</tr>
<tr style='mso-height-source:userset;height:32.0pt;'>
	<td colspan="6" style='vertical-align:top;text-align:left;font-weight:bold;border-left:none;border-right:none;font-size:10.0pt;'>CERTIFICATION: I certify to the best of my knowledge and belief that this report is
	correct and complete and <br/> that all outlays and unliquidated obligations are for the purposes set forth in the award documents.
	</td>
</tr>
<tr style='mso-height-source:userset;height:26.3pt;'>
	<td  colspan="3" style='vertical-align:top;text-align:left;border-left:none;border-bottom:none;'>TYPED OR PRINTED NAME AND TITLE<br/>
	<span style='text-align:left;font-weight:bold;'>&#160;</span></td>
	<td colspan="3" style='vertical-align:top;text-align:left;border-right:none;border-bottom:none;'>TELEPHONE&#160;(AREA CODE, NUMBER, EXT.)<br/>
		<span style='text-align:left;font-weight:bold;'>
		<xsl:variable name ="Phone"><xsl:value-of select="/Submissions/Submission/Agency/@PhoneNumber"/></xsl:variable> 
		<xsl:choose>
		<xsl:when test="$Phone !=''">
		<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber,1,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber,4,3)"/>-<xsl:value-of select="substring(/Submissions/Submission/Agency/@PhoneNumber,6,4)"/>
		</xsl:when>
		</xsl:choose>
		</span>
	</td>
</tr>
<tr style='mso-height-source:userset;height:26.3pt;'>
	<td  colspan="3" style='vertical-align:top;text-align:left;border-left:none;border-bottom:none;'>SIGNATURE OF AUTHORIZED CERTIFYING OFFICER</td>
	<td colspan="3" style='vertical-align:top;text-align:left;border-right:none;border-bottom:none;'>DATE REPORT SUBMITTED
	<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    <xsl:value-of select="/Submissions/Submission/SignDate"/>
    </span></td>
</tr>

<tr style='mso-height-source:userset;height:26.3pt;'>
	<td colspan="2" style='border-left:none;'>STAMP/CERTIFY DATE
		<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>
    	</td>
	<td colspan="1" style=''>LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	</span>
    	</td>
	<td colspan="3" style='border-right:none;'>LAST UPDATED ON
		<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
	</td>
</tr>
<tr style='mso-height-source:userset;height:12.0pt;padding:0pt;vertical-align:bottom;'> 
	<td colspan="4" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-bottom:none;border-right:none;font-weight:bold;'>FORM FCS-665 (8-89) Previous edition may be used until exhausted</td>
	<td colspan="2" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
	Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
	</td>
</tr>
<tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'> 
	<td colspan="4" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
	<td colspan="2" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
</tr>
</table>
</body>
</html>

</xsl:template>
</xsl:stylesheet>