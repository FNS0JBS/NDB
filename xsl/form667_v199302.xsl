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
<xsl:variable name ="showFYQ"><xsl:value-of select="/Submissions/Submission/ForCYMonth/@FiscalQuarter"/></xsl:variable> 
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
	<col style="mso-width-source:userset;width:87.5pt"/>
	<col style="mso-width-source:userset;width:53.7pt"/>
	<col style="mso-width-source:userset;width:73.9pt"/>
	<col style="mso-width-source:userset;width:52.7pt"/>
	<col style="mso-width-source:userset;width:27.7pt"/>
	<col style="mso-width-source:userset;width:80.3pt"/>
	<col style="mso-width-source:userset;width:26.4pt"/>
	<col style="mso-width-source:userset;width:54.0pt"/>
	<col style="mso-width-source:userset;width:80.3pt"/>

	<tr style='mso-height-source:userset;height:8.5pt;'> 
		<td colspan="9" style='border-top:none;text-align:right;border-left:none;border-right:none;border-bottom:none;font-size:6.0pt;font-weight:bold;vertical-align:justify;'> 
		FORM APPROVED OMB NO. 0584-0385 (Expires 07/31/06)
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.5pt;'> 
		<td colspan="9" style='border: 2pt solid;border-left:none;border-right:none;border-bottom:none;font-size:8pt;text-align:center;vertical-align:top;'> 
		UNITED STATES DEPARTMENT OF AGRICULTURE
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:9.5pt;'> 
		<td colspan="9" style='border-bottom:none;border-left:none;border-right:none;border-top:none;font-size:7pt;text-align:center;'> 
		Food and Nutrition Service
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:15.6pt;'> 
		<td colspan="9" style='text-align:center;font-size:10.0pt;font-weight:bold;border-top:none;border-bottom:none;border-right:none;border-left:none;'> 
		REPORT OF THE EMERGENCY FOOD ASSISTANCE PROGRAM (TEFAP) ADMINISTRATIVE COSTS
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:57.5pt;'> 
		<td colspan="9" style='text-align:justify;border-top: 1.2pt solid;font-weight:bold;border-right:none;border-left:none;vertical-align:top;'> 
		Public reporting burden for this collection of information is estimated to vary from 1/2 hour to 8 hours per response, with an
		average of 3-1/2 hours per response, including the time for reviewing instructions, searching existing data sources, gathering and
		maintaining the data needed, and completing and reviewing the collection of information. Send comments regarding this burden
		estimated or any other aspect of this collection of information, including suggestions for reducing this burden, to Department of
		Paperwork Reduction Project (OMB #0584-0385), Washington, D.C. 20503.
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'> 
		<td colspan="1" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>1.&#160;ID NUMBER
		</td>
		<td colspan="6" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>2.&#160;STATE AGENCY
		</td>
		<td colspan="2" style='text-align:left;border-top:none;border-left:none;border-bottom:none;border-right:none;vertical-align:top;'>3.&#160;FINAL REPORT
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:14.1pt;'>
		<td colspan="1" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>
		</td>
		<td colspan="6" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
		</td>
    <!--
		<td colspan="2" style='border-top:none;text-align:left;vertical-align:top;border-right:none;font-weight:bold;'>
			<xsl:if test="/Submissions/Submission/IsFinal=1">
			&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ &#160;NO
			</xsl:if>
			<xsl:if test="/Submissions/Submission/IsFinal=0">
			&#160;&#160;&#160;&#160;__&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
			</xsl:if>		
		</td>
    -->
    <td colspan="2" style='border-top:none;text-align:left;vertical-align:top;border-right:none;font-weight:bold;'>
      <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeId='CLOSE'">
        &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ &#160;NO
      </xsl:if>
      <xsl:if test="/Submissions/Submission/SubmissionType/@SubmissionTypeId='INITIAL'">
        &#160;&#160;&#160;&#160;__&#160;YES&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
      </xsl:if>
    </td>
    
	</tr>
	<tr style='mso-height-source:userset;height:11.3pt;'>
		<td colspan="1" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>&#160;</td>
		<td colspan="6" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;'>&#160;</td>
		<td colspan="2" style='text-align:left;border-top:none;border-left:none;border-bottom:none;vertical-align:top;border-right:none;'>4.&#160;BASIS</td>
	</tr>
	<tr style='mso-height-source:userset;height:14.1pt;'>
		<td colspan="1" style='text-align:left;border-top:none;border-left:none;vertical-align:top;'>&#160;</td>
		<td colspan="6" style='text-align:left;border-top:none;border-left:none;vertical-align:top;'>&#160;</td>
		<td colspan="2" style='text-align:left;border-right:none;border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;__&#160;CASH &#160;&#160;&#160;&#160;__&#160; ACCRUAL</td>
	</tr>
	<tr style='mso-height-source:userset;height:14.1pt;'>
		<td colspan="4" style='text-align:center;border-left:none;border-bottom:none;font-size:8.0pt;font-weight:bold'>5.&#160;GRANT PERIOD</td>
		<td colspan="5"  style='text-align:center;border-right:none;border-bottom:none;font-size:8.0pt;font-weight:bold;'>6.&#160;PERIOD COVERED BY THIS REPORT</td>
	</tr>
	
	
	<tr style='mso-height-source:userset;height:14.1pt;'>
		<td colspan="4" style='text-align:center;border-bottom:none;border-top:none;border-left:none;vertical-align:middle;'>
		GY <b><xsl:value-of select="/Submissions/Submission/ForCYMonth/@FiscalYear"/></b></td>
		<td colspan="5" style='text-align:center;border-bottom:none;border-right:none;border-top:none;vertical-align:middle;'>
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

	
	
	
	<tr style='mso-height-source:userset;height:14.1pt;'>
		<td colspan="9" style='text-align:center;font-size:8.0pt;font-weight:bold;vertical-align:top;border-right:none;border-left:none;'>7.&#160;STATUS OF FUNDS</td>
	</tr>
	<tr style='mso-height-source:userset;height:14.1pt;'>
		<td colspan="3" style='border-left:none;border-bottom:none;'>&#160;</td>
		<td colspan="6" style='text-align:center;border-right:none;font-weight:bold;'>Activities/Functions</td>
	</tr>
	<tr style='mso-height-source:userset;height:21.6pt;'>
		<td colspan="3" style='vertical-align:top;text-align:center;font-weight:bold;border-left:none;border-top:none;'>Transactions</td>
		<td colspan="2" style='vertical-align:top;text-align:center;font-weight:bold;'>I - State Level Costs</td>
		<td colspan="1" style='vertical-align:top;text-align:center;font-weight:bold;'>II - State Paid EFO Costs</td>
		<td colspan="2" style='vertical-align:top;text-align:center;font-weight:bold;'>III - Local-Paid EFO Costs</td>
		<td colspan="1" style='vertical-align:top;text-align:center;font-weight:bold;border-right:none;'>IV - Total Costs</td>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>a.&#160;Net Outlays Previously Reported</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7a'"/>
    	<xsl:with-param name="calcuFlag" select="1"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>b.&#160;Net Outlays This Quarter</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7b'"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>c.&#160;Net Outlays To Date (Sum of lines a and b)</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7c'"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-size:7pt;font-weight:bold;'>STATE AGENCY's SHARE OF NET OUTLAYS,<br/> CONSISTING OF:<br/>
		<span style='font-weight:bold;font-size:8pt;'>d.&#160;Third-Party In-Kind Contributions</span></td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7d'"/>
    	<xsl:with-param name="colorFlag" select="1"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>e.&#160;Cash Outlays</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7e'"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>f.&#160;Total State Agency's Share of Net Outlays <br/> &#160;&#160;&#160; (Sum of lines d and e)</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7f'"/>
    	<xsl:with-param name="calcuFlag" select="1"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>g.&#160;Federal Share of Net Outlays <br/> &#160;&#160;&#160; (Lines c minus line f)</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7g'"/>
    	<xsl:with-param name="calcuFlag" select="1"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>h.&#160;Total Unliquidated Obligations</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7h'"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>i.&#160;State Agency's Share of Unliquidated Obligations</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7i'"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>j.&#160;Federal Share of Unliquidated Obligations <br/> &#160;&#160;&#160;(Line h minus line i)</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7j'"/>
    	<xsl:with-param name="calcuFlag" select="1"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>k.&#160;Total Federal Share (Sum of lines g and j)</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7k'"/>
    	<xsl:with-param name="calcuFlag" select="1"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>l.&#160;Total Federal Funds Authorized</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7l'"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:29.2pt;'>
		<td colspan="3" style='vertical-align:middle;text-align:left;border-left:none;font-weight:bold;'>m.&#160;Unobligated Balance of Federal Funds <br/> &#160;&#160;&#160;&#160;&#160;&#160;(Line l minus line k)</td>
		<xsl:call-template name="printFormSectionIRow">
    	<xsl:with-param name="currRowNumber" select="'7m'"/>
    	<xsl:with-param name="calcuFlag" select="1"/>
    	</xsl:call-template>
	</tr>
	<tr style='mso-height-source:userset;height:26.3pt;'>
		<td colspan="9" style='vertical-align:top;text-align:left;font-weight:bold;border-left:none;border-right:none;'>8.&#160;CERTIFICATION: I certify to the best of my knowledge and belief that this report is
		correct and complete and that all outlays and <br/>&#160;&#160;&#160;&#160;unliquidated obligations are for the purposes set forth in the award documents.
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:24.3pt;'>
		<td  colspan="4" style='vertical-align:top;text-align:left;border-left:none;border-bottom:none;'>NAME AND TITLE (Typed or Printed)<br/><span style='font-weight:bold'>&#160;</span></td>
		<td colspan="5" style='vertical-align:top;text-align:left;border-right:none;border-bottom:none;'>TELEPHONE NUMBER<br/>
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
	<tr style='mso-height-source:userset;height:24.3pt;'>
		<td  colspan="4" style='vertical-align:top;text-align:left;border-left:none;border-bottom:none;'>SIGNATURE (Certifying Official)<br/><span style='font-weight:bold'>&#160;</span></td>
		<td colspan="5" style='vertical-align:top;text-align:left;border-right:none;border-bottom:none;'>DATE (Report Submitted)<br/><span style='font-weight:bold'>	
		<xsl:value-of select="/Submissions/Submission/SignDate"/></span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:24.3pt;'>
		<td colspan="4" style='border-left:none;'>STAMP/CERTIFY DATE
			<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/StampDate"/>
    		</span>
    	 </td>
		<td colspan="3" style=''>LAST UPDATED BY
			<br/><span style='text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    		</span>
    	 </td>
		<td colspan="2" style='border-right:none;'>LAST UPDATED ON
			<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    		</span>
		</td>
	</tr>
	<tr style='mso-height-source:userset;height:12.0pt;padding:0pt;vertical-align:bottom;'> 
		<td colspan="3" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-667 (2-93)</td>
		<td colspan="6" style='border-width:0pt;padding:0pt;border: 2pt solid;vertical-align:bottom;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
 		</td>
  </tr>
  <tr style='mso-height-source:userset;height:8.8pt;padding:0pt;vertical-align:top;'> 
		<td colspan="3" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
		<td colspan="6" style='border-width:0pt;padding:0pt;vertical-align:top;font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>Page 1 of 1</td>
  </tr>
</table>
</body>
</html>

</xsl:template>
<!--			 printFormSectionIRow 						-->
	<xsl:template name="printFormSectionIRow">
	<xsl:param name="currRowNumber"/>
	<xsl:param name="colorFlag"/>
	<xsl:param name="calcuFlag"/>	
	<td colspan="2">
		<xsl:choose>
		<xsl:when test=	"$calcuFlag!=1">
			<xsl:attribute name="style">
			<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
			</xsl:attribute>
		</xsl:when>
	    <xsl:otherwise>
		    <xsl:attribute name="style">
			<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
			</xsl:attribute>
		</xsl:otherwise>
		 </xsl:choose>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
	</td>
	<td colspan="1">
		<xsl:choose>
		<xsl:when test=	"$colorFlag!=1 and $calcuFlag!=1">
			<xsl:attribute name="style">
			<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
			</xsl:attribute>
		</xsl:when>
		<xsl:when test=	"$colorFlag!=1 and $calcuFlag=1">
			<xsl:attribute name="style">
			<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
			</xsl:attribute>
		</xsl:when>
		<xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'vertical-align:bottom;background:silver;mso-pattern:auto none;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
		</xsl:choose>
	    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td colspan="2">
		<xsl:choose>
		<xsl:when test=	"$colorFlag!=1 and $calcuFlag!=1">
	    	<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    	</xsl:attribute>
	    </xsl:when>
	    <xsl:when test=	"$colorFlag!=1 and $calcuFlag=1">
			<xsl:attribute name="style">
			<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
			</xsl:attribute>
		</xsl:when>
	    <xsl:otherwise>
	    	<xsl:attribute name="style">
	    		<xsl:value-of select="'vertical-align:bottom;background:silver;mso-pattern:auto none;'" />
	    	</xsl:attribute>
	    </xsl:otherwise>
	    </xsl:choose>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
     </xsl:template>
</xsl:stylesheet>