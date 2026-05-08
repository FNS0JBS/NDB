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

<xsl:variable name="maxNumberDisaster">
	<xsl:value-of select="/Submissions/Submission/MaxPage" />
</xsl:variable>

<xsl:variable name="totalNumberDisaster">
	<xsl:value-of select="1+ sum(Submissions/Submission/SubmissionData/Row[@RowOrder='212' or @RowOrder='312' or @RowOrder='412']/Column[@ColumnOrder = 1]/@Value)" />
</xsl:variable>

<xsl:variable name="disasterOrder1">
	<xsl:value-of select="1" />
</xsl:variable>

<xsl:variable name="disasterOrder2">
	<xsl:value-of select="1+ sum(Submissions/Submission/SubmissionData/Row[@RowOrder='212']/Column[@ColumnOrder = 1]/@Value)" />
</xsl:variable>

<xsl:variable name="disasterOrder3">
	<xsl:value-of select="1+ sum(Submissions/Submission/SubmissionData/Row[@RowOrder='212' or @RowOrder='312']/Column[@ColumnOrder = 1]/@Value)" />
</xsl:variable>

<xsl:variable name="disasterOrder4">
	<xsl:value-of select="1+ sum(Submissions/Submission/SubmissionData/Row[@RowOrder='212' or @RowOrder='312' or @RowOrder='412']/Column[@ColumnOrder = 1]/@Value)" />
</xsl:variable>

<xsl:variable name="item5Length">
	<xsl:value-of select="20" />
</xsl:variable>

<xsl:variable name="item10Length">
	<xsl:value-of select="13" />
</xsl:variable>

<xsl:variable name="totalNumberListItem5_1">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=1 and @RowOrder='13010'])" />
</xsl:variable>

<xsl:variable name="totalNumberListItem5_2">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=2 and @RowOrder='23010'])" />
</xsl:variable>

<xsl:variable name="totalNumberListItem5_3">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=3 and @RowOrder='33010'])" />
</xsl:variable>

<xsl:variable name="totalNumberListItem5_4">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=4 and @RowOrder='43010'])" />
</xsl:variable>

<xsl:variable name="totalNumberListItem10_1">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=1 and @RowOrder='111020'])" />
</xsl:variable>

<xsl:variable name="totalNumberListItem10_2">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=2 and @RowOrder='211020'])" />
</xsl:variable>

<xsl:variable name="totalNumberListItem10_3">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=3 and @RowOrder='311020'])" />
</xsl:variable>

<xsl:variable name="totalNumberListItem10_4">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=4 and @RowOrder='411020'])" />
</xsl:variable>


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
	{mso-header-data:"&amp;R &amp;\0022 Arial\,Bold\0022 &amp;6 OMB APPROVED NO. 0584-0037\000AExpiration Date: 07/31/2014";
	mso-footer-data:"&amp;R &amp;\0022 Arial\,Regular\0022 &amp;6 Page &amp;P of &amp;N";
	margin:.60in .25in .75in .25in;
	mso-horizontal-page-align:center;
	mso-header-margin:.25in;
	mso-footer-margin:.50in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
<!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
	<!--width:543pt-->
  width:552pt}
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
      &lt;x:Print>
       &lt;x:ValidPrinterInfo/>
<!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
       <!--&lt;x:Scale>93&lt;/x:Scale>-->
        &lt;x:Scale>91&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      
      &lt;x:RowBreak>
       &lt;x:Row>47&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>94&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>141&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>188&lt;/x:Row>
      &lt;/x:RowBreak>
      
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
    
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
<col style="mso-width-source:userset;width:72pt"/>
<col style="mso-width-source:userset;width:18pt"/>
<col style="mso-width-source:userset;width:27pt"/>
  <!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
<!--<col style="mso-width-source:userset;width:21pt"/>-->
  <col style="mso-width-source:userset;width:30pt"/>
  
<col style="mso-width-source:userset;width:39pt"/>
<col style="mso-width-source:userset;width:60pt"/>
<col style="mso-width-source:userset;width:60pt"/>
<col style="mso-width-source:userset;width:45pt"/>
<col style="mso-width-source:userset;width:15pt"/>
<col style="mso-width-source:userset;width:60pt"/>
<col style="mso-width-source:userset;width:60pt"/>
<col style="mso-width-source:userset;width:66pt"/>

<xsl:call-template name="printDisaster1">
	<xsl:with-param name="disasterNumber" select="$disasterOrder1"/>
</xsl:call-template>

<xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='212']/Column[@ColumnOrder = 1]/@Value = 1">
	<xsl:call-template name="printDisaster2">
		<xsl:with-param name="disasterNumber" select="$disasterOrder2"/>
	</xsl:call-template>
</xsl:if>

<xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='312']/Column[@ColumnOrder = 1]/@Value = 1">
	<xsl:call-template name="printDisaster3">
		<xsl:with-param name="disasterNumber" select="$disasterOrder3"/>
	</xsl:call-template>
</xsl:if>

<xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='412']/Column[@ColumnOrder = 1]/@Value = 1">
	<xsl:call-template name="printDisaster4">
		<xsl:with-param name="disasterNumber" select="$disasterOrder4"/>
	</xsl:call-template>
</xsl:if>


<xsl:if test="($totalNumberListItem5_1 &gt; $item5Length)
	or ($totalNumberListItem10_1 &gt; $item10Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='1801']/Column[@ColumnOrder='3']/@Value = 1)
	">
<xsl:call-template name="printAttachment1"/>
</xsl:if>

<xsl:if test="(Submissions/Submission/SubmissionData/Row[@RowOrder='212']/Column[@ColumnOrder = 1]/@Value = 1) and
	(($totalNumberListItem5_2 &gt; $item5Length)
	or ($totalNumberListItem10_2 &gt; $item10Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='2801']/Column[@ColumnOrder='3']/@Value = 1))
	">
<xsl:call-template name="printAttachment2"/>
</xsl:if>

<xsl:if test="(Submissions/Submission/SubmissionData/Row[@RowOrder='312']/Column[@ColumnOrder = 1]/@Value = 1) and
	(($totalNumberListItem5_3 &gt; $item5Length)
	or ($totalNumberListItem10_3 &gt; $item10Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='3801']/Column[@ColumnOrder='3']/@Value = 1))
	">
<xsl:call-template name="printAttachment3"/>
</xsl:if>

<xsl:if test="(Submissions/Submission/SubmissionData/Row[@RowOrder='412']/Column[@ColumnOrder = 1]/@Value = 1) and
	(($totalNumberListItem5_4 &gt; $item5Length)
	or ($totalNumberListItem10_4 &gt; $item10Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='4801']/Column[@ColumnOrder='3']/@Value = 1))
	">
<xsl:call-template name="printAttachment4"/>
</xsl:if>



<!-- for debugging
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='vertical-align:middle;'>
		<xsl:value-of select="$totalNumberListItem10_1"/>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
		<xsl:value-of select="$totalNumberListItem10_2"/>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
		<xsl:value-of select="$totalNumberListItem10_3"/>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
		<xsl:value-of select="$totalNumberListItem10_4"/>
    </td>
</tr>
-->


</table>

</body>
</html>

</xsl:template>

<xsl:template name= "printRow5_1">
<xsl:param name="startSortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
  </tr>
  
</xsl:template>


<xsl:template name= "printRow5_2">
<xsl:param name="startSortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
  </tr>
  
</xsl:template>

<xsl:template name= "printRow5_3">
<xsl:param name="startSortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
  </tr>
  
</xsl:template>

<xsl:template name= "printRow5_4">
<xsl:param name="startSortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=$startSortOrder]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=$startSortOrder+7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=$startSortOrder+14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
  </tr>
  
</xsl:template>

<xsl:template name= "printRow10_1">
<xsl:param name="sortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="5" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='3']/@TextValue"/>&#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='4']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='5']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='6']/@TextValue"/>
		</span>
    </td>
    <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='7']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='8']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='9']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='111020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='10']/@TextValue"/>
		</span>
    </td>
    </tr>
</xsl:template>

<xsl:template name= "printRow10_2">
<xsl:param name="sortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="5" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='3']/@TextValue"/>&#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='4']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='5']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='6']/@TextValue"/>
		</span>
    </td>
    <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='7']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='8']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='9']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='211020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='10']/@TextValue"/>
		</span>
    </td>
    </tr>
</xsl:template>

<xsl:template name= "printRow10_3">
<xsl:param name="sortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="5" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='3']/@TextValue"/>&#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='4']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='5']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='6']/@TextValue"/>
		</span>
    </td>
    <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='7']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='8']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='9']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='311020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='10']/@TextValue"/>
		</span>
    </td>
    </tr>
</xsl:template>

<xsl:template name= "printRow10_4">
<xsl:param name="sortOrder" />
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="5" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='3']/@TextValue"/>&#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='4']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
		<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='5']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='6']/@TextValue"/>
		</span>
    </td>
    <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='7']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;color:blue;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='8']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='9']/@TextValue"/>
		</span>
    </td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    	<span style='font-weight:bold;'>
			<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='411020'and @SortOrder=$sortOrder]/Column[@ColumnOrder='10']/@TextValue"/>
		</span>
    </td>
    </tr>
</xsl:template>

<xsl:template name="printBeforeItem1">
 <tr style='mso-height-source:userset;height:2pt;font-weight:bold;'> 
    <td colspan="12" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right"></div>
    </td>
  </tr>
  
  <tr  style='mso-height-source:userset;height:12.0pt;'>
	<td colspan="6" style='border-bottom:none;border-top: 2pt solid;'></td>
	<td colspan="6" style='border-bottom:none;border-top: 2pt solid;'></td>		
  </tr>
 
  <tr style='mso-height-source:userset;'>  
    <td colspan="6" style='border-right:none;vertical-align:bottom;border-bottom:none;border-top:none;font-size:7pt;height:12.0pt;font-weight:bold;'>
      <div align="center">U.S. Department of Agriculture - Food and Nutrition Service</div>
     </td>  
     <td colspan="6" rowspan="2" style='border-top:none ;height:84.0pt;'> 
		According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of
		information unless it displays a valid OMB control number. The valid OMB control number for this information
		collection is 0584-0037. The time required to complete this information collection is estimated to
		average .42 hours per response, including the time for reviewing instructions, searching existing data
		sources, gathering and maintaining the data need, and completing reviewing the collection information.
	</td>	  
  </tr>
  
   <tr  style='mso-height-source:userset;height:72.0pt;'>
	<td colspan="6" style='align:center;vertical-align:top;border-top:none;font-size:13pt;font-weight:bold;'> 
		<div align="center">Report of Commodity Distribution for<br/>Disaster Relief</div>
	</td>		
  </tr>
  
  <tr  style='mso-height-source:userset;height:24.0pt;'>
	<td colspan="12" style='border-top:none ;'> 
		Submit completed report to: Regional Administrator, Food and Nutrition Service, USDA, no later than 45 days
		after completion of emergency relief operations. (Note: Replacement cannot be authorized until form is
		reviewed and approved.)
	</td>		
  </tr>
  
</xsl:template>

<xsl:template name="printItem5Header">
<tr style='mso-height-source:userset;'>
    <td colspan="6" style='border-right:none;vertical-align:middle;'>5. Total # of persons receiving commodity, by county:</td> 
    <td colspan="6" style='border-left:none;'></td>   
  </tr>
 
 <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='vertical-align:middle;'><div align="center">County</div></td>
    <td colspan="2" style='vertical-align:middle;'><div align="center">Total # Persons</div></td>
    <td colspan="2" style='vertical-align:middle;'><div align="center">County</div></td>
    <td colspan="2" style='vertical-align:middle;'><div align="center">Total # Persons</div></td>
    <td colspan="2" style='vertical-align:middle;'><div align="center">County</div></td>
    <td colspan="1" style='vertical-align:middle;'><div align="center">Total # Persons</div></td>
  </tr>
</xsl:template>

<xsl:template name="printItem5AttachmentHeader">
<tr style='mso-height-source:userset;'>
    <td colspan="6" style='border-right:none;vertical-align:middle;'>5. Total # of persons receiving commodity, by county:</td> 
    <td colspan="6" style='border-left:none;'></td>   
  </tr>
 
 <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='vertical-align:middle;'><div align="center">County</div></td>
    <td colspan="6" style='vertical-align:middle;'><div align="center">Total # Persons</div></td>
  </tr>
</xsl:template>

<xsl:template name="printItem10Header">
<tr style='mso-height-source:userset;'>
    <td colspan="12" style='vertical-align:middle;'>10. Commodities Distributed:</td> 
  </tr>
  
   <tr style='mso-height-source:userset;height:24.0pt;'>
    <td colspan="5" style='vertical-align:middle;'><div align="center">Commodity Code &amp; Description</div></td>
    <td colspan="1" style='vertical-align:middle;'><div align="center">D.O. Number (Optional)</div></td>
    <td colspan="1" style='vertical-align:middle;'><div align="center"># of Cases</div></td>
    <td colspan="2" style='vertical-align:middle;'><div align="center">Case Weight</div></td>
    <td colspan="1" style='vertical-align:middle;'><div align="center">Case Value</div></td>
    <td colspan="1" style='vertical-align:middle;'><div align="center">Total Pounds</div></td>
    <td colspan="1" style='vertical-align:middle;'><div align="center">Total Value</div></td>
   </tr>

</xsl:template>

<xsl:template name="printItem10Total_1">
<tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
    <td colspan="3" style='border-right:none;vertical-align:middle;'></td>
    <td colspan="2" style='border-left:none;vertical-align:middle;'>Total:</td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="2" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='11153']/Column[@ColumnOrder='7']/@Value"/>
	</span>
    </td>
    <!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
  <!--<td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='11153']/Column[@ColumnOrder='8']/@Value"/>
	</span>
    </td>-->
  <td colspan="1" style='vertical-align:middle;mso-number-format:"$#,##0.00_);\($#,##0.00\)"'>
    <span style='font-weight:bold;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='11153']/Column[@ColumnOrder='8']/@Value"/>
    </span>
  </td>
</tr>
</xsl:template>

<xsl:template name="printItem10Total_2">
<tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
    <td colspan="3" style='border-right:none;vertical-align:middle;'></td>
    <td colspan="2" style='border-left:none;vertical-align:middle;'>Total:</td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="2" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='21153']/Column[@ColumnOrder='7']/@Value"/>
	</span>
    </td>
  <!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
    <!--<td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='21153']/Column[@ColumnOrder='8']/@Value"/>
	</span>
    </td>-->
  <td colspan="1" style='vertical-align:middle;mso-number-format:"$#,##0.00_);\($#,##0.00\)"'>
    <span style='font-weight:bold;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='21153']/Column[@ColumnOrder='8']/@Value"/>
    </span>
  </td>
</tr>
</xsl:template>

<xsl:template name="printItem10Total_3">
<tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
    <td colspan="3" style='border-right:none;vertical-align:middle;'></td>
    <td colspan="2" style='border-left:none;vertical-align:middle;'>Total:</td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="2" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='31153']/Column[@ColumnOrder='7']/@Value"/>
	</span>
    </td>
  <!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
    <!--<td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='31153']/Column[@ColumnOrder='8']/@Value"/>
	</span>
    </td>-->
  <td colspan="1" style='vertical-align:middle;mso-number-format:"$#,##0.00_);\($#,##0.00\)"'>
    <span style='font-weight:bold;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='31153']/Column[@ColumnOrder='8']/@Value"/>
    </span>
  </td>
</tr>
</xsl:template>

<xsl:template name="printItem10Total_4">
<tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
    <td colspan="3" style='border-right:none;vertical-align:middle;'></td>
    <td colspan="2" style='border-left:none;vertical-align:middle;'>Total:</td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="2" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='41153']/Column[@ColumnOrder='7']/@Value"/>
	</span>
    </td>
  <!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
    <!--<td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
    <span style='font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='41153']/Column[@ColumnOrder='8']/@Value"/>
	</span>
    </td>-->
  <td colspan="1" style='vertical-align:middle;mso-number-format:"$#,##0.00_);\($#,##0.00\)"'>
    <span style='font-weight:bold;'>
      <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='41153']/Column[@ColumnOrder='8']/@Value"/>
    </span>
  </td>
</tr>
</xsl:template>

<xsl:template name="printItem10TotalEmpty">
<tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
    <td colspan="3" style='border-right:none;vertical-align:middle;'></td>
    <td colspan="2" style='border-left:none;vertical-align:middle;'>Total:</td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="2" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>
    <td colspan="1" style='vertical-align:middle;'></td>    
</tr>
</xsl:template>

<xsl:template name="printFromItem12">
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="5" style='border-bottom:none;vertical-align:top;'>12. Signature</td>
    <td colspan="5" style='border-bottom:none;vertical-align:top;'>13. Title</td>
    <td colspan="2" style='border-bottom:none;vertical-align:top;'>14: Date</td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="5" style='border-top:none;'></td>
    <td colspan="5" style='border-top:none;'></td>
    <td colspan="2" style='border-top:none;'></td>
  </tr>

  <tr style='mso-height-source:userset;height:24.0pt;'>
    <td colspan="12" style='font-size:7pt;border-bottom:none;border-top:none;vertical-align:middle;'>
      This report is required by Regulations (7 CFR, Part 250).<br/>
      The result of the emergency relief operations need to be comprehensive, accurate, and timely.
    </td>
  </tr>
  
<tr style='mso-height-source:userset;height:36pt;'> 
  <td colspan="5" style='border-bottom: 2pt solid;'>STAMP/CERTIFY DATE<br/>
    <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt;'>
      <xsl:value-of select="/Submissions/Submission/StampDate"/>
    </span>
  </td>
  <td colspan="5" style='border-bottom: 2pt solid;'>LAST UPDATED BY
    <br/><span style='text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	</span>
  </td>
  <td colspan="2" style='border-bottom: 2pt solid;'>LAST UPDATED ON
    <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
    <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    </span>
  </td>
</tr>


  
<tr style='mso-height-source:userset;height:23pt;'> 
  <td colspan="5" style='vertical-align:justify;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-292-A (4-11) Previous Editions are Obsolete</td>
  <td colspan="5" style='text-align:center;font-size:20pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
    SBU
  </td>
  <td colspan="2" style='font-size:6pt;text-align:right;vertical-align:justify;border-left:none;border-bottom:none;border-right:none;'>
  Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/> 
   </td>
</tr>

<tr style='mso-height-source:userset;height:10.2pt;'> 
  <td colspan="5" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
  <td colspan="5" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
  </td>
  <td colspan="2" style='text-align:right;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'><!--Page 1 of 1--></td>
</tr>

</xsl:template>

<xsl:template name="printDisaster1">
	<xsl:param name="disasterNumber" />
	
<xsl:call-template name="printBeforeItem1"/>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>1. State</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'> 2. Agency</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>3. Agency Code</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>4. Disaster Dates:</td>
  </tr>

  <!--///CR3728; Changed By: EWu; Purpose: New version of FNS-292A (0411); List of other components affected: newFormEngine.js,formengine.js,FormRule292A.cs,form292A_v201104.xsl-->
  <!--<tr style='mso-height-source:userset;height:12.0pt;'>-->
  <tr style='mso-height-source:userset;height:24.0pt;'>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Agency/@Name"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/></td>
    <td colspan="3" style='border-top:none;'><span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1101']/Column[@ColumnOrder='1']/@TextValue"/>
    </span>
    </td>
  </tr>
 
 <xsl:call-template name="printItem5Header"/>
 
  <xsl:call-template name="printRow5_1">
	<xsl:with-param name="startSortOrder" select="1"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_1">
	<xsl:with-param name="startSortOrder" select="2"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_1">
	<xsl:with-param name="startSortOrder" select="3"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_1">
	<xsl:with-param name="startSortOrder" select="4"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_1">
	<xsl:with-param name="startSortOrder" select="5"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_1">
	<xsl:with-param name="startSortOrder" select="6"/>
  </xsl:call-template>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13010' and @SortOrder=14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    
    <td colspan="2" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
    
    <xsl:choose>
    <xsl:when test="$totalNumberListItem5_1 &gt; $item5Length">
    <td colspan="1" style='border-left:none;'>
    </td>
    </xsl:when>
    <xsl:otherwise>
    <td colspan="1" style='border-left:none;'>
      <span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1353']/Column[@ColumnOrder = 3]/@Value"/>
      </span>
    </td>
    </xsl:otherwise>
    </xsl:choose>
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="4" style='vertical-align:top;border-right:none;'>6. Type of Feeding:</td>
    
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1402']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__Household</td>    
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1402']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Household</td>    
		</xsl:when>
		<xsl:otherwise><td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Household</td>
		</xsl:otherwise>
	</xsl:choose>
 
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:bottom;'>7. Type of disaster:</td> 
    <td colspan="6" style='border-bottom:none;'></td>   
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>Presidential Declaration:</td> 
    
    <xsl:choose>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1502']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:when>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1502']/Column[@ColumnOrder='1']/@Value = 0">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> No</td>
	</xsl:when>
	<xsl:otherwise>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:otherwise>      
	</xsl:choose>
	
    
    <td colspan="6" style='border-top:none;border-bottom:none;'>8. Name of agency(s) issuing commodity to recipients:</td> 
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1601']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1601']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1601']/Column[@ColumnOrder='1']/@Value = 3">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Tornado</td> 
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:otherwise>
    </xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1801']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> American Red Cross</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'>__ American Red Cross</td>
		</xsl:otherwise>
	</xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1801']/Column[@ColumnOrder='2']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Salvation Army</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;'>__ Salvation Army</td>
		</xsl:otherwise>
	</xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
  
  
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1601']/Column[@ColumnOrder='1']/@Value = 4">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td>   
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1601']/Column[@ColumnOrder='1']/@Value = 9">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>
			<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (specify)&#160;&#160;
			<span style='font-weight:bold;color:blue'>
				<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1601']/Column[@ColumnOrder='2']/@TextValue"/>
			</span>
		</td>   
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td> 
		</xsl:otherwise>
	</xsl:choose>

    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1801']/Column[@ColumnOrder='3']/@Value = 1">
		<td colspan="6" style='border-top:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (Specify)</td>  </xsl:when>
		<xsl:otherwise>
		<td colspan="6" style='border-top:none;'>__ Other (Specify)</td> 
		</xsl:otherwise>
	</xsl:choose>
	   
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='border-bottom:none;vertical-align:bottom;'>9. Period of Issuance to Disaster Relief Recipients (MM, DD, YYYY):</td> 
   </tr>
	<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-top:none;border-right:none;vertical-align:bottom;'>From:
    <span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1901']/Column[@ColumnOrder='2']/@TextValue"/>
    </span>
    </td> 
	<td colspan="9" style='border-top:none;border-left:none;vertical-align:top;'>Through:
	<span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1901']/Column[@ColumnOrder='4']/@TextValue"/>
    </span>
    </td> 
   </tr>
   
   <xsl:call-template name="printItem10Header"/>
   
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="1"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="2"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="3"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="4"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="5"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="6"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="7"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="8"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="9"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="10"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="11"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="12"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_1">
		<xsl:with-param name="sortOrder" select="13"/>
	</xsl:call-template>
	
<xsl:choose>
	<xsl:when test="$totalNumberListItem10_1 &gt; $item10Length">
		<xsl:call-template name="printItem10TotalEmpty"/>
	</xsl:when>
	<xsl:otherwise>
		<xsl:call-template name="printItem10Total_1"/>
	</xsl:otherwise>
</xsl:choose>

  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='vertical-align:top;border-bottom:none;'>11. Remarks (attach sheet if necessary)</td>
  </tr>
  <tr style='mso-height-source:userset;height:100.0pt;'>
    <td colspan="12" style='vertical-align:top;border-top:none;'>
    <span style='font-weight:bold;color:blue'>
	&#160;
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='11201']/Column[@ColumnOrder='1']/@TextValue"/>
	</span>
  </td>
  </tr>

<xsl:call-template name="printFromItem12"/>
  
</xsl:template>

<xsl:template name="printDisaster2">
	<xsl:param name="disasterNumber" />
	
<xsl:call-template name="printBeforeItem1"/>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>1. State</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'> 2. Agency</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>3. Agnecy Code</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>4. Disater Dates:</td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Agency/@Name"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/></td>
    <td colspan="3" style='border-top:none;'><span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2101']/Column[@ColumnOrder='1']/@TextValue"/>
    </span>
    </td>
  </tr>
 
 <xsl:call-template name="printItem5Header"/>
 
  <xsl:call-template name="printRow5_2">
	<xsl:with-param name="startSortOrder" select="1"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_2">
	<xsl:with-param name="startSortOrder" select="2"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_2">
	<xsl:with-param name="startSortOrder" select="3"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_2">
	<xsl:with-param name="startSortOrder" select="4"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_2">
	<xsl:with-param name="startSortOrder" select="5"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_2">
	<xsl:with-param name="startSortOrder" select="6"/>
  </xsl:call-template>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23010' and @SortOrder=14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    
    <td colspan="2" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
    
    <xsl:choose>
    <xsl:when test="$totalNumberListItem5_2 &gt; $item5Length">
    <td colspan="1" style='border-left:none;'>
    </td>
    </xsl:when>
    <xsl:otherwise>
    <td colspan="1" style='border-left:none;'>
      <span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2353']/Column[@ColumnOrder = 3]/@Value"/>
      </span>
    </td>
    </xsl:otherwise>
    </xsl:choose>
    
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="4" style='vertical-align:top;border-right:none;'>6. Type of Feeding:</td>
    
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2402']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__Household</td>    
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2402']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Household</td>    
		</xsl:when>
		<xsl:otherwise><td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Household</td>
		</xsl:otherwise>
	</xsl:choose>
 
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:bottom;'>7. Type of disaster:</td> 
    <td colspan="6" style='border-bottom:none;'></td>   
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>Presidential Declaration:</td> 
    
    <xsl:choose>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2502']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:when>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2502']/Column[@ColumnOrder='1']/@Value = 0">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> No</td>
	</xsl:when>
	<xsl:otherwise>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:otherwise>      
	</xsl:choose>
	
    
    <td colspan="6" style='border-top:none;border-bottom:none;'>8. Name of agency(s) issuing commodity to recipients:</td> 
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2601']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2601']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2601']/Column[@ColumnOrder='1']/@Value = 3">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Tornado</td> 
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:otherwise>
    </xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2801']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> American Red Cross</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'>__ American Red Cross</td>
		</xsl:otherwise>
	</xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2801']/Column[@ColumnOrder='2']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Salvation Army</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;'>__ Salvation Army</td>
		</xsl:otherwise>
	</xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
  
  
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2601']/Column[@ColumnOrder='1']/@Value = 4">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td>   
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2601']/Column[@ColumnOrder='1']/@Value = 9">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>
			<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (specify)&#160;&#160;
			<span style='font-weight:bold;color:blue'>
				<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2601']/Column[@ColumnOrder='2']/@TextValue"/>
			</span>
		</td> 
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td> 
		</xsl:otherwise>
	</xsl:choose>

    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2801']/Column[@ColumnOrder='3']/@Value = 1">
		<td colspan="6" style='border-top:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (Specify)</td>  </xsl:when>
		<xsl:otherwise>
		<td colspan="6" style='border-top:none;'>__ Other (Specify)</td> 
		</xsl:otherwise>
	</xsl:choose>
	   
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='border-bottom:none;vertical-align:bottom;'>9. Period of Issuance to Disaster Relief Recipients (MM, DD, YYYY):</td> 
   </tr>
	<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-top:none;border-right:none;vertical-align:bottom;'>From:
    <span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2901']/Column[@ColumnOrder='2']/@TextValue"/>
    </span>
    </td> 
	<td colspan="9" style='border-top:none;border-left:none;vertical-align:top;'>Through:
	<span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2901']/Column[@ColumnOrder='4']/@TextValue"/>
    </span>
    </td> 
   </tr>
   
   <xsl:call-template name="printItem10Header"/>
   
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="1"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="2"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="3"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="4"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="5"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="6"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="7"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="8"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="9"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="10"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="11"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="12"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_2">
		<xsl:with-param name="sortOrder" select="13"/>
	</xsl:call-template>
	
	<xsl:choose>
	<xsl:when test="$totalNumberListItem10_2 &gt; $item10Length">
		<xsl:call-template name="printItem10TotalEmpty"/>
	</xsl:when>
	<xsl:otherwise>
		<xsl:call-template name="printItem10Total_2"/>
	</xsl:otherwise>
	</xsl:choose>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='vertical-align:top;border-bottom:none;'>11. Remarks (attach sheet if necessary)</td>
  </tr>
  <tr style='mso-height-source:userset;height:100.0pt;'>
    <td colspan="12" style='vertical-align:top;border-top:none;'>
    <span style='font-weight:bold;color:blue'>
	&#160;
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='21201']/Column[@ColumnOrder='1']/@TextValue"/>
	</span>
  </td>
  </tr>

<xsl:call-template name="printFromItem12"/>
  
</xsl:template>


<xsl:template name="printDisaster3">
	<xsl:param name="disasterNumber" />
	
<xsl:call-template name="printBeforeItem1"/>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>1. State</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'> 2. Agency</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>3. Agnecy Code</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>4. Disater Dates:</td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Agency/@Name"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/></td>
    <td colspan="3" style='border-top:none;'><span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3101']/Column[@ColumnOrder='1']/@TextValue"/>
    </span>
    </td>
  </tr>
 
 <xsl:call-template name="printItem5Header"/>
 
  <xsl:call-template name="printRow5_3">
	<xsl:with-param name="startSortOrder" select="1"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_3">
	<xsl:with-param name="startSortOrder" select="2"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_3">
	<xsl:with-param name="startSortOrder" select="3"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_3">
	<xsl:with-param name="startSortOrder" select="4"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_3">
	<xsl:with-param name="startSortOrder" select="5"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_3">
	<xsl:with-param name="startSortOrder" select="6"/>
  </xsl:call-template>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33010' and @SortOrder=14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    
    <td colspan="2" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
    
    <xsl:choose>
    <xsl:when test="$totalNumberListItem5_3 &gt; $item5Length">
    <td colspan="1" style='border-left:none;'>
    </td>
    </xsl:when>
    <xsl:otherwise>
    <td colspan="1" style='border-left:none;'>
      <span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3353']/Column[@ColumnOrder = 3]/@Value"/>
      </span>
    </td>
    </xsl:otherwise>
    </xsl:choose>
    
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="4" style='vertical-align:top;border-right:none;'>6. Type of Feeding:</td>
    
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3402']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__Household</td>    
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3402']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Household</td>    
		</xsl:when>
		<xsl:otherwise><td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Household</td>
		</xsl:otherwise>
	</xsl:choose>
 
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:bottom;'>7. Type of disaster:</td> 
    <td colspan="6" style='border-bottom:none;'></td>   
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>Presidential Declaration:</td> 
    
    <xsl:choose>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3502']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:when>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3502']/Column[@ColumnOrder='1']/@Value = 0">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> No</td>
	</xsl:when>
	<xsl:otherwise>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:otherwise>      
	</xsl:choose>
	
    
    <td colspan="6" style='border-top:none;border-bottom:none;'>8. Name of agency(s) issuing commodity to recipients:</td> 
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3601']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3601']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3601']/Column[@ColumnOrder='1']/@Value = 3">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Tornado</td> 
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:otherwise>
    </xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3801']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> American Red Cross</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'>__ American Red Cross</td>
		</xsl:otherwise>
	</xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3801']/Column[@ColumnOrder='2']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Salvation Army</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;'>__ Salvation Army</td>
		</xsl:otherwise>
	</xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
  
  
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3601']/Column[@ColumnOrder='1']/@Value = 4">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td>   
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3601']/Column[@ColumnOrder='1']/@Value = 9">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>
			<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (specify)&#160;&#160;
			<span style='font-weight:bold;color:blue'>
				<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3601']/Column[@ColumnOrder='2']/@TextValue"/>
			</span>
		</td> 
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td> 
		</xsl:otherwise>
	</xsl:choose>

    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3801']/Column[@ColumnOrder='3']/@Value = 1">
		<td colspan="6" style='border-top:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (Specify)</td>  </xsl:when>
		<xsl:otherwise>
		<td colspan="6" style='border-top:none;'>__ Other (Specify)</td> 
		</xsl:otherwise>
	</xsl:choose>
	   
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='border-bottom:none;vertical-align:bottom;'>9. Period of Issuance to Disaster Relief Recipients (MM, DD, YYYY):</td> 
   </tr>
	<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-top:none;border-right:none;vertical-align:bottom;'>From:
    <span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3901']/Column[@ColumnOrder='2']/@TextValue"/>
    </span>
    </td> 
	<td colspan="9" style='border-top:none;border-left:none;vertical-align:top;'>Through:
	<span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3901']/Column[@ColumnOrder='4']/@TextValue"/>
    </span>
    </td> 
   </tr>
   
   <xsl:call-template name="printItem10Header"/>
   
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="1"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="2"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="3"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="4"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="5"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="6"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="7"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="8"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="9"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="10"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="11"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="12"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_3">
		<xsl:with-param name="sortOrder" select="13"/>
	</xsl:call-template>
	
	<xsl:choose>
	<xsl:when test="$totalNumberListItem10_3 &gt; $item10Length">
		<xsl:call-template name="printItem10TotalEmpty"/>
	</xsl:when>
	<xsl:otherwise>
		<xsl:call-template name="printItem10Total_3"/>
	</xsl:otherwise>
	</xsl:choose>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='vertical-align:top;border-bottom:none;'>11. Remarks (attach sheet if necessary)</td>
  </tr>
  <tr style='mso-height-source:userset;height:100.0pt;'>
    <td colspan="12" style='vertical-align:top;border-top:none;'>
    <span style='font-weight:bold;color:blue'>
	&#160;
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='31201']/Column[@ColumnOrder='1']/@TextValue"/>
	</span>
  </td>
  </tr>

<xsl:call-template name="printFromItem12"/>
  
</xsl:template>

<xsl:template name="printDisaster4">
	<xsl:param name="disasterNumber" />
	
<xsl:call-template name="printBeforeItem1"/>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>1. State</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'> 2. Agency</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>3. Agnecy Code</td>
    <td colspan="3" style='border-bottom:none;vertical-align:top;'>4. Disater Dates:</td>
  </tr>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'><xsl:value-of select="/Submissions/Submission/Agency/@Name"/></td>
    <td colspan="3" style='border-top:none;font-weight:bold;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/></td>
    <td colspan="3" style='border-top:none;'><span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4101']/Column[@ColumnOrder='1']/@TextValue"/>
    </span>
    </td>
  </tr>
 
 <xsl:call-template name="printItem5Header"/>
 
  <xsl:call-template name="printRow5_4">
	<xsl:with-param name="startSortOrder" select="1"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_4">
	<xsl:with-param name="startSortOrder" select="2"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_4">
	<xsl:with-param name="startSortOrder" select="3"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_4">
	<xsl:with-param name="startSortOrder" select="4"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_4">
	<xsl:with-param name="startSortOrder" select="5"/>
  </xsl:call-template>
  
  <xsl:call-template name="printRow5_4">
	<xsl:with-param name="startSortOrder" select="6"/>
  </xsl:call-template>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=7]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=7]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=14]/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43010' and @SortOrder=14]/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    
    <td colspan="2" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
    
    <xsl:choose>
    <xsl:when test="$totalNumberListItem5_4 &gt; $item5Length">
    <td colspan="1" style='border-left:none;'>
    </td>
    </xsl:when>
    <xsl:otherwise>
    <td colspan="1" style='border-left:none;'>
      <span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4353']/Column[@ColumnOrder = 3]/@Value"/>
      </span>
    </td>
    </xsl:otherwise>
    </xsl:choose>
    
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="4" style='vertical-align:top;border-right:none;'>6. Type of Feeding:</td>
    
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4402']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__Household</td>    
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4402']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Household</td>    
		</xsl:when>
		<xsl:otherwise><td colspan="8" style='vertical-align:top;border-left:none;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Congregate&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;__ Household</td>
		</xsl:otherwise>
	</xsl:choose>
 
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:bottom;'>7. Type of disaster:</td> 
    <td colspan="6" style='border-bottom:none;'></td>   
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>Presidential Declaration:</td> 
    
    <xsl:choose>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4502']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:when>
	<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4502']/Column[@ColumnOrder='1']/@Value = 0">
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> No</td>
	</xsl:when>
	<xsl:otherwise>
		<td colspan="2" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Yes</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ No</td>
	</xsl:otherwise>      
	</xsl:choose>
	
    
    <td colspan="6" style='border-top:none;border-bottom:none;'>8. Name of agency(s) issuing commodity to recipients:</td> 
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4601']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4601']/Column[@ColumnOrder='1']/@Value = 2">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4601']/Column[@ColumnOrder='1']/@Value = 3">
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Tornado</td> 
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;'>__ Flood</td> 
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;border-left:none;'>__ Hurricane</td>   
		<td colspan="2" style='border-top:none;border-bottom:none;border-left:none;'>__ Tornado</td> 
		</xsl:otherwise>
    </xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4801']/Column[@ColumnOrder='1']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> American Red Cross</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;border-right:none;'>__ American Red Cross</td>
		</xsl:otherwise>
	</xsl:choose>
    
    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4801']/Column[@ColumnOrder='2']/@Value = 1">
		<td colspan="3" style='border-top:none;border-bottom:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Salvation Army</td>
		</xsl:when>
		<xsl:otherwise>
		<td colspan="3" style='border-top:none;border-bottom:none;'>__ Salvation Army</td>
		</xsl:otherwise>
	</xsl:choose>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
  
  
	<xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4601']/Column[@ColumnOrder='1']/@Value = 4">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td>   
		</xsl:when>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4601']/Column[@ColumnOrder='1']/@Value = 9">
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>
			<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (specify)&#160;&#160;
			<span style='font-weight:bold;color:blue'>
				<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4601']/Column[@ColumnOrder='2']/@TextValue"/>
			</span>
		</td> 
		</xsl:when>
		<xsl:otherwise>
		<td colspan="1" style='border-top:none;border-right:none;vertical-align:bottom;'>__ Earthquake</td> 
		<td colspan="5" style='border-top:none;border-left:none;'>__ Other (specify)</td> 
		</xsl:otherwise>
	</xsl:choose>

    <xsl:choose>
		<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4801']/Column[@ColumnOrder='3']/@Value = 1">
		<td colspan="6" style='border-top:none;'><span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> Other (Specify)</td>  </xsl:when>
		<xsl:otherwise>
		<td colspan="6" style='border-top:none;'>__ Other (Specify)</td> 
		</xsl:otherwise>
	</xsl:choose>
	   
  </tr>
  
   <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='border-bottom:none;vertical-align:bottom;'>9. Period of Issuance to Disaster Relief Recipients (MM, DD, YYYY):</td> 
   </tr>
	<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="3" style='border-top:none;border-right:none;vertical-align:bottom;'>From:
    <span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4901']/Column[@ColumnOrder='2']/@TextValue"/>
    </span>
    </td> 
	<td colspan="9" style='border-top:none;border-left:none;vertical-align:top;'>Through:
	<span style='font-weight:bold;color:blue'>
    &#160;
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4901']/Column[@ColumnOrder='4']/@TextValue"/>
    </span>
    </td> 
   </tr>
   
   <xsl:call-template name="printItem10Header"/>
   
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="1"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="2"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="3"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="4"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="5"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="6"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="7"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="8"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="9"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="10"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="11"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="12"/>
	</xsl:call-template>
	<xsl:call-template name="printRow10_4">
		<xsl:with-param name="sortOrder" select="13"/>
	</xsl:call-template>
	
	<xsl:choose>
	<xsl:when test="$totalNumberListItem10_4 &gt; $item10Length">
		<xsl:call-template name="printItem10TotalEmpty"/>
	</xsl:when>
	<xsl:otherwise>
		<xsl:call-template name="printItem10Total_4"/>
	</xsl:otherwise>
	</xsl:choose>

  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="12" style='vertical-align:top;border-bottom:none;'>11. Remarks (attach sheet if necessary)</td>
  </tr>
  <tr style='mso-height-source:userset;height:100.0pt;'>
    <td colspan="12" style='vertical-align:top;border-top:none;'>
    <span style='font-weight:bold;color:blue'>
	&#160;
	<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='41201']/Column[@ColumnOrder='1']/@TextValue"/>
	</span>
  </td>
  </tr>

<xsl:call-template name="printFromItem12"/>
  
</xsl:template>


<xsl:template name="printAttachment1">
<tr style='mso-height-source:userset;height:2pt;font-weight:bold;'> 
  <td colspan="12" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'> 
    <div align="right"></div>
  </td>
</tr>

<tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
  <td colspan="12" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
  Attachment for Disaster 1
  </td>
</tr>

<xsl:if test="$totalNumberListItem5_1 &gt; $item5Length">
	<xsl:call-template name="printRow5_1_remaining"/>
</xsl:if>

<tr style='mso-height-source:userset;height:12.0pt;'>
	<td colspan="12" style='vertical-align:middle;'>8. Name of agency(s) issuing commodity to recipients: Other (Specify)</td>
</tr>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1825']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1825']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1825']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1825']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1825']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1826']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1826']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1826']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1826']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1826']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1827']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1827']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1827']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1827']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1827']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1828']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1828']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1828']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1828']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1828']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1829']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1829']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1829']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1829']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1829']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='18210']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='18210']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='18210']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='18210']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='18210']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 

<xsl:if test="$totalNumberListItem10_1 &gt; $item10Length">
	<xsl:call-template name="printRow10_1_remaining"/>
</xsl:if>
  
</xsl:template>

<xsl:template name="printAttachment2">
<tr style='mso-height-source:userset;height:2pt;font-weight:bold;'> 
  <td colspan="12" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'> 
    <div align="right"></div>
  </td>
</tr>

<tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
  <td colspan="12" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
  Attachment for Disaster 2
  </td>
</tr>

<xsl:if test="$totalNumberListItem5_2 &gt; $item5Length">
	<xsl:call-template name="printRow5_2_remaining"/>
</xsl:if>

<tr style='mso-height-source:userset;height:12.0pt;'>
	<td colspan="12" style='vertical-align:middle;'>8. Name of agency(s) issuing commodity to recipients: Other (Specify)</td>
</tr>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2825']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2825']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2825']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2825']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2825']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2826']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2826']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2826']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2826']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2826']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2827']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2827']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2827']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2827']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2827']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2828']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2828']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2828']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2828']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2828']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2829']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2829']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2829']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2829']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2829']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28210']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28210']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28210']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28210']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='28210']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 

<xsl:if test="$totalNumberListItem10_2 &gt; $item10Length">
	<xsl:call-template name="printRow10_2_remaining"/>
</xsl:if>

</xsl:template>

<xsl:template name="printAttachment3">
<tr style='mso-height-source:userset;height:2pt;font-weight:bold;'> 
  <td colspan="12" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'> 
    <div align="right"></div>
  </td>
</tr>

<tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
  <td colspan="12" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
  Attachment for Disaster 3
  </td>
</tr>

<xsl:if test="$totalNumberListItem5_3 &gt; $item5Length">
	<xsl:call-template name="printRow5_3_remaining"/>
</xsl:if>

<tr style='mso-height-source:userset;height:12.0pt;'>
	<td colspan="12" style='vertical-align:middle;'>8. Name of agency(s) issuing commodity to recipients: Other (Specify)</td>
</tr>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3825']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3825']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3825']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3825']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3825']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3826']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3826']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3826']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3826']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3826']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3827']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3827']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3827']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3827']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3827']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3828']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3828']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3828']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3828']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3828']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3829']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3829']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3829']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3829']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3829']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38210']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38210']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38210']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38210']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='38210']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 

<xsl:if test="$totalNumberListItem10_3 &gt; $item10Length">
	<xsl:call-template name="printRow10_3_remaining"/>
</xsl:if>

</xsl:template>

<xsl:template name="printAttachment4">
<tr style='mso-height-source:userset;height:2pt;font-weight:bold;'> 
  <td colspan="12" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'> 
    <div align="right"></div>
  </td>
</tr>

<tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
  <td colspan="12" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
  Attachment for Disaster 4
  </td>
</tr>

<xsl:if test="$totalNumberListItem5_4 &gt; $item5Length">
	<xsl:call-template name="printRow5_4_remaining"/>
</xsl:if>

<tr style='mso-height-source:userset;height:12.0pt;'>
	<td colspan="12" style='vertical-align:middle;'>8. Name of agency(s) issuing commodity to recipients: Other (Specify)</td>
</tr>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4825']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4825']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4825']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4825']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4825']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4826']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4826']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4826']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4826']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4826']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4827']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4827']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4827']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4827']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4827']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4828']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4828']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4828']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4828']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4828']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4829']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4829']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4829']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4829']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4829']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 
<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='48210']/Column[@ColumnOrder = 1]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='48210']/Column[@ColumnOrder = 2]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='48210']/Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="3" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='48210']/Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
    <td colspan="2" style='vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='48210']/Column[@ColumnOrder = 5]/@TextValue"/>
    </span>
    </td>
</tr> 

<xsl:if test="$totalNumberListItem10_4 &gt; $item10Length">
	<xsl:call-template name="printRow10_4_remaining"/>
</xsl:if>

</xsl:template>

<xsl:template name="printRow5_1_remaining">

<xsl:call-template name="printItem5AttachmentHeader"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='1' and @RowOrder='13010' and (@SortOrder &gt; $item5Length) ]">
<xsl:sort select="@RowIdentifier"/>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
</tr> 
</xsl:for-each>	

<td colspan="6" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
<td colspan="6" style='border-left:none;'>
  <span style='font-weight:bold;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1353']/Column[@ColumnOrder = 3]/@Value"/>
  </span>
</td>

</xsl:template>

<xsl:template name="printRow5_2_remaining">

<xsl:call-template name="printItem5AttachmentHeader"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='2' and @RowOrder='23010' and (@SortOrder &gt; $item5Length) ]">
<xsl:sort select="@RowIdentifier"/>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
</tr> 
</xsl:for-each>	

<td colspan="6" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
<td colspan="6" style='border-left:none;'>
  <span style='font-weight:bold;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2353']/Column[@ColumnOrder = 3]/@Value"/>
  </span>
</td>
    
</xsl:template>

<xsl:template name="printRow5_3_remaining">

<xsl:call-template name="printItem5AttachmentHeader"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='3' and @RowOrder='33010' and (@SortOrder &gt; $item5Length) ]">
<xsl:sort select="@RowIdentifier"/>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
</tr> 
</xsl:for-each>	

<td colspan="6" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
<td colspan="6" style='border-left:none;'>
  <span style='font-weight:bold;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3353']/Column[@ColumnOrder = 3]/@Value"/>
  </span>
</td>
    
</xsl:template>

<xsl:template name="printRow5_4_remaining">

<xsl:call-template name="printItem5AttachmentHeader"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='4' and @RowOrder='43010' and (@SortOrder &gt; $item5Length) ]">
<xsl:sort select="@RowIdentifier"/>

<tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
    </span>
    </td>
    <td colspan="6" style='border-bottom:none;vertical-align:middle;'>
    <span style='font-weight:bold;color:blue;'>
    <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
    </span>
    </td>
</tr> 
</xsl:for-each>	

<td colspan="6" style='border-right:none;vertical-align:middle;'><div align="center">Total # Persons</div></td>
<td colspan="6" style='border-left:none;'>
  <span style='font-weight:bold;'>
    <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4353']/Column[@ColumnOrder = 3]/@Value"/>
  </span>
</td>
    
</xsl:template>

<xsl:template name="printRow10_1_remaining">

<xsl:call-template name="printItem10Header"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='1' and @RowOrder='111020' and (@SortOrder &gt; $item10Length) ]">
<xsl:sort select="@RowIdentifier"/>

<xsl:call-template name="printRow10_1">
	<xsl:with-param name="sortOrder" select="@SortOrder"/>
</xsl:call-template>

</xsl:for-each>

<xsl:call-template name="printItem10Total_1"/>

</xsl:template>

<xsl:template name="printRow10_2_remaining">

<xsl:call-template name="printItem10Header"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='2' and @RowOrder='211020' and (@SortOrder &gt; $item10Length) ]">
<xsl:sort select="@RowIdentifier"/>

<xsl:call-template name="printRow10_2">
	<xsl:with-param name="sortOrder" select="@SortOrder"/>
</xsl:call-template>

</xsl:for-each>

<xsl:call-template name="printItem10Total_2"/>

</xsl:template>

<xsl:template name="printRow10_3_remaining">

<xsl:call-template name="printItem10Header"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='3' and @RowOrder='311020' and (@SortOrder &gt; $item10Length) ]">
<xsl:sort select="@RowIdentifier"/>

<xsl:call-template name="printRow10_3">
	<xsl:with-param name="sortOrder" select="@SortOrder"/>
</xsl:call-template>

</xsl:for-each>

<xsl:call-template name="printItem10Total_3"/>

</xsl:template>

<xsl:template name="printRow10_4_remaining">

<xsl:call-template name="printItem10Header"/>

<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='4' and @RowOrder='411020' and (@SortOrder &gt; $item10Length) ]">
<xsl:sort select="@RowIdentifier"/>

<xsl:call-template name="printRow10_4">
	<xsl:with-param name="sortOrder" select="@SortOrder"/>
</xsl:call-template>

</xsl:for-each>

<xsl:call-template name="printItem10Total_4"/>

</xsl:template>


</xsl:stylesheet>