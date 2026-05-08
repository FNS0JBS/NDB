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
<xsl:variable name = "showColNumber">4</xsl:variable> 
<xsl:variable name ="showSubmissionTypeId"><xsl:value-of select="/Submissions/Submission/SubmissionType/@SubmissionTypeId"/></xsl:variable>
<xsl:variable name ="revisionNo"><xsl:value-of select='/Submissions/Submission/Revision'/></xsl:variable>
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
	margin:.7in .0in .5in .0in;
	mso-horizontal-page-align:center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:potrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:576.2pt}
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
     &lt;x:Scale>95&lt;/x:Scale>
   &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
   &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
  &lt;/x:Print>
  &lt;x:Selected/>
  &lt;x:DoNotDisplayGridlines/>
 &lt;/x:WorksheetOptions>
  &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>33&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>76&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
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
      &lt;x:Scale>92&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>33&lt;/x:Row>
      &lt;/x:RowBreak>
      &lt;x:RowBreak>
       &lt;x:Row>76&lt;/x:Row>
      &lt;/x:RowBreak>
     &lt;/x:RowBreaks>
    &lt;/x:PageBreaks>
    &lt;x:ExcelName>
  &lt;x:Name>Print_Area&lt;/x:Name>
  &lt;x:SheetIndex>1&lt;/x:SheetIndex>
  &lt;x:Formula>=Page!$A$1:$O$93&lt;/x:Formula>
 &lt;/x:ExcelName>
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
<col style="mso-width-source:userset;width:29.0pt"/>
<col style="mso-width-source:userset;width:29.0pt"/>
<col style="mso-width-source:userset;width:86.0pt"/>
<col style="mso-width-source:userset;width:45.7pt"/>
<col style="mso-width-source:userset;width:15.5pt"/>
<col style="mso-width-source:userset;width:47.5pt"/>
<col style="mso-width-source:userset;width:25.2pt"/>
<col style="mso-width-source:userset;width:20.7pt"/>
<col style="mso-width-source:userset;width:42.5pt"/>
<col style="mso-width-source:userset;width:20.7pt"/>
<col style="mso-width-source:userset;width:20.7pt"/>
<col style="mso-width-source:userset;width:32.0pt"/>
<col style="mso-width-source:userset;width:38.2pt"/>
<col style="mso-width-source:userset;width:53.9pt"/>
<col style="mso-width-source:userset;width:70.6pt"/>
<!-- page 1 -->
  <tr style='mso-height-source:userset;height:10.2pt;font-weight:bold;'> 
    <td colspan="15" style='vertical-align:justify;font-size:6pt;border-bottom:none;border-top:none;border-left:none;border-right:none;'> 
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.2pt;'>
    <td colspan="15" style='vertical-align:justify;font-size:6pt;border:2.0pt solid #c0c0c0;border-top:none;border-left:none;border-right:none;'>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'> 
		<td rowspan = "1" colspan="4" style='vertical-align:bottom;font-weight:bold;font-size:8.0pt;text-align:center;border-left:none;border-bottom:none;'>U.S DEPARTMENT OF AGRICULTURE</td>
		<td rowspan = "3" colspan="7" style='vertical-align:top;font-size:8.0pt;text-align:left;'>1.&#160;STATE
			<br/><br/><span style='font-weight:bold;'>
			&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/><br/>
			&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
			</span>
		</td>
		<td rowspan = "7" colspan="4" style='border-left:none;border-right:none;vertical-align:top;text-align:left;'>
		4.&#160;TYPE OF SUBMISSION<br/>&#160;&#160;&#160;&#160;&#160;(<span style='font-style:italic'>"X" ONE</span>)<br/><br/>
		<xsl:choose>
			<xsl:when test="$showSubmissionTypeId ='30D'">
				&#160;&#160;&#160;&#160;&#160;A.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;30&#160;-&#160;DAY,&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/><br/><br/>
			</xsl:when>
			<xsl:otherwise>
				&#160;&#160;&#160;&#160;&#160;A.&#160;___&#160;&#160;30&#160;-&#160;DAY <br/><br/>
			</xsl:otherwise>
		</xsl:choose>
		<xsl:choose>
			<xsl:when test="$showSubmissionTypeId ='60D'">
				&#160;&#160;&#160;&#160;&#160;B.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;60&#160;-&#160;DAY&#160;(Optional),&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/><br/><br/>
			</xsl:when>
			<xsl:otherwise>
				&#160;&#160;&#160;&#160;&#160;B.&#160;___&#160;&#160;60&#160;-&#160;DAY&#160;(Optional)<br/><br/>
			</xsl:otherwise>
		</xsl:choose>
		<xsl:choose>
			<xsl:when test="$showSubmissionTypeId ='90D'">
        <xsl:choose>
          <xsl:when test="$revisionNo = 0 ">
            &#160;&#160;&#160;&#160;&#160;C.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;90&#160;-&#160;DAY,&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/><br/><br/>
          </xsl:when>
          <xsl:otherwise>
            &#160;&#160;&#160;&#160;&#160;C.&#160;___&#160;&#160;90&#160;-&#160;DAY<br/><br/>
          </xsl:otherwise>
        </xsl:choose>
			</xsl:when>
			<xsl:otherwise>
				&#160;&#160;&#160;&#160;&#160;C.&#160;___&#160;&#160;90&#160;-&#160;DAY<br/><br/>
			</xsl:otherwise>
		</xsl:choose>
      <xsl:choose>
        <xsl:when test="$showSubmissionTypeId ='90D'" >
          <xsl:choose>
            <xsl:when test="$revisionNo > 0 ">
              &#160;&#160;&#160;&#160;&#160;D.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;90&#160;-&#160;DAY<br/>
              &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Revision NO.&#160;<u>
                <xsl:value-of select='/Submissions/Submission/Revision'/>
              </u><br/>
              &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(1 = 1st rev.; 2 = 2nd, etc.)<br/>
            </xsl:when>
            <xsl:otherwise>
              &#160;&#160;&#160;&#160;&#160;D.&#160;___&#160;&#160;90&#160;-&#160;DAY<br/>
              &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Revision NO.&#160;____<br/>
              &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(1 = 1st rev.; 2 = 2nd, etc.)<br/>
            </xsl:otherwise>
          </xsl:choose>
        </xsl:when>
        <xsl:otherwise>
          &#160;&#160;&#160;&#160;&#160;D.&#160;___&#160;&#160;90&#160;-&#160;DAY<br/>
          &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;Revision NO.&#160;____<br/>
          &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;(1 = 1st rev.; 2 = 2nd, etc.)<br/>
        </xsl:otherwise>
      </xsl:choose>
		<xsl:choose>
			<xsl:when test="$showSubmissionTypeId ='CLOSE'">
				&#160;&#160;&#160;&#160;&#160;E.&#160;<span style='text-decoration:underline;font-weight:bold'>&#160;&#160;X&#160;&#160;</span>&#160;&#160;CLOSEOUT,&#160;Revision&#160;<xsl:value-of select='/Submissions/Submission/Revision'/>
			</xsl:when>
			<xsl:otherwise>
				&#160;&#160;&#160;&#160;&#160;E.&#160;___&#160;&#160;CLOSEOUT
			</xsl:otherwise>
		</xsl:choose>
      <br/><br/>
      &#160;&#160;&#160;&#160;&#160;F.&#160;___&#160;&#160;OTHER - <i>(Describe)</i>
		</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.32pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:bottom;font-size:8.0pt;text-align:center;border-left:none;border-bottom:none;border-top:none'>FOOD AND NUTRITION SERVICE</td>
  </tr>
  <tr style='mso-height-source:userset;height:45.0pt;'> 
    <td rowspan = "1" colspan="4" style='border-left:none;border-top:none;border-bottom:none;'>&#160;</td>
  </tr>    
  <tr style='mso-height-source:userset;height:42.0pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:bottom;font-weight:bold;font-size:11.0pt;text-align:bottom;text-align:center;border-left:none;border-bottom:none;border-top:none;'>REPORT OF THE CHILD <br/>AND ADULT CARE<br/>FOOD PROGRAM</td>
    <td rowspan = "2" colspan="7" style='vertical-align:top;font-size:8.0pt;text-align:left;'>
		2. CALENDAR YEAR<br/><br/>
		<span style='font-weight:bold;'>
		&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/ForCYMonth/@CalendarYear"/>
		</span>
	</td>
</tr>
  <tr style='mso-height-source:userset;height:30.45pt;'> 
    <td rowspan = "1" colspan="4" style='font-weight:bold;font-size:12.0pt;text-align:center;border-left:none;border-bottom:none;border-top:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:38.0pt;'> 
		<td rowspan = "1" colspan="4" style='vertical-align:Top;horizontal-align:left;font-size:7.0pt;text-align:left;border-left:none;border-top:none;border-bottom:none;'>STATE AGENCY: Submit report according to the instructions 30 AND 90 days following
		the month being reported. Send original to the Regional Administrator, Food and Nutrition Service.
		</td>
		<td rowspan="2" colspan="7" style='vertical-align:top;font-size:8.0pt;text-align:left;'>
			3. MONTH<br/><br/>
			<span style='font-weight:bold;'>
			&#160;&#160;&#160;&#160;<xsl:value-of select="substring-before(/Submissions/Submission/ForCYMonth/@Description, ' ')"/>
			</span>
		</td>		
  </tr>
  <tr style='mso-height-source:userset;height:35.28pt;'> 
		<td rowspan = "1" colspan="4" style='border-left:none;border-top:none;'>&#160;</td>
  </tr>
  <tr style='mso-height-source:userset;height:30pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:left;font-size:7.0pt;'>
    According to the Paperwork Reduction Act of 1995, no persons are required
    to respond to a collection of information unless it displays a valid OMB control number. The valid OMB control
    number for this collection of information is 0584-0055. The time required to complete this information 
    collection is estimated to average 1 hour per response, including the time to review instructions, search
    existing data resources, gather the data needed and complete and review the information collection.
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART A - (NO.&#160;HOMES)</td>
  </tr>
  <tr style='mso-height-source:userset;height:25.5pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>REPORT MONTHLY</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>1 - 50 HOMES<br/>(A)</td>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>51 - 200<br/>(B)</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>201 - 1000<br/>(C)</td>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;'>1001 +<br/>(D)</td>
    <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;'>TOTAL<br/>(E)</td>
  </tr>
  <tr style='mso-height-source:userset;height:29.0pt;'> 
    <td rowspan = "2" colspan="1"  style='text-align:center;vertical-align:middle;border-left:none;border-bottom:none;mso-rotate:90;font-family:Arial black;font-weight:bold;'>
		<span style="width:49.0pt;filter:progid:DXImageTransform.Microsoft.Matrix(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');font-family:Arial;font-weight:bold;">
		DAY CARE HOMES
		</span>
    </td>
    <td rowspan = "1" colspan="3" valign="bottom" style='vertical-align:middle;border-left:none;text-align:left;font-size:7.0pt;'>
    6.&#160;No. of sponsoring organizations of day care<br/>&#160;&#160;&#160;&#160;homes administering between ..... 
    </td>
		<xsl:call-template name="FormPartARow">
    	<xsl:with-param name="currRowNumber" select="6"/>
    	</xsl:call-template>
  </tr>
<tr style='mso-height-source:userset;height:29.0pt;'> 
	<td rowspan = "1" colspan="3" valign="bottom" style='vertical-align:middle;border-left:none;font-size:7.0pt;'>7.&#160;No. of day care homes for which sponsoring<br/> organizations are eligible to receive &#160;&#160;&#160;&#160; reimbursement based on rate for.....</td>
    	<xsl:call-template name="FormPartARow">
    	<xsl:with-param name="currRowNumber" select="7"/>
    	</xsl:call-template>
   </tr>
  <tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART B</td>
  </tr>
  <tr style='mso-height-source:userset;height:20.0pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:bottom;text-align:center;border-left:none;border-bottom:none;font-weight:bold;font-size:8.0pt;'>REPORT QUARTERLY</td>
    <td rowspan = "2" colspan="2" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>CHILD CARE<br/>CENTERS ONLY<br/>(A)</td>
    <td rowspan = "2" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>DAY CARE<br/>HOMES ONLY<br/>(B1)</td>
    <td rowspan = "2" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>CENTERS &amp;<br/>HOMES<br/>(B2)</td>
    <td rowspan = "2" colspan="2" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>ADULT CARE<br/><br/>(C)</td>
    <td rowspan = "2" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;font-size:8.0pt;'>TOTAL<br/><br/>(D)</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.0pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:top;text-align:center;border-left:none;border-top:none;font-style:italic;font-size:8.0pt;'>(Dec., March, June and Sept.)</td>
  </tr>
  <tr style='mso-height-source:userset;height:26.5pt;'> 
    <td rowspan = "5" colspan="1" style='vertical-align:middle;border-left:none;border-bottom:none;font-weight:bold;text-align:center;mso-rotate:90;'>
		<span id="mydiv1" style="width:53.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PARTICIPATION
		</span>
   </td>
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>8.&#160;No. of institutions (see definition)</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;border-left:none;color:blue;text-align:right;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=8]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
	</td>							  
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;color:blue;text-align:right;font-weight:bold;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=8]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
	</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;color:blue;text-align:right;font-weight:bold;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=8]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
	</td>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;border-right:none;color:blue;text-align:right;font-weight:bold;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=8]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
	</td>
    <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:right;'>
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=8]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:10.5pt;'>
	<td rowspan = "2" colspan="3" style='border-bottom:none;border-top:none;'></td>
	<td rowspan = "2" colspan="2" style='vertical-align:middle;border-top:none;text-align:center;font-size:8.0pt;'>ALL CHILD<br/>CARE CENTERS</td>
	<td rowspan = "2" colspan="2" style='vertical-align:middle;border-top:none;border-bottom:none;text-align:center;font-size:8.0pt;'>TIER I</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-bottom:none;border-top:none;text-align:center;font-size:8.0pt;'>TIER II</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;border-bottom:none;border-top:none;text-align:center;font-size:8.0pt;'>TIER II</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-bottom:none;border-top:none;text-align:center;font-size:8.0pt;'>TIER II</td>
	<td rowspan = "2" colspan="2" style='border-top:none;border-bottom:none;'></td>
	<td rowspan = "2" colspan="" style='border-right:none;border-bottom:none;border-top:none;'></td> 
  </tr>
  <tr style='mso-height-source:userset;height:10.5pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:top;border-top:none;text-align:center;font-size:8.0pt;font-style:italic;'>All Higher</td>
	<td rowspan = "1" colspan="2" style='vertical-align:top;border-top:none;text-align:center;font-size:8.0pt;font-style:italic;'>All Lower</td>
	<td rowspan = "1" colspan="1" style='vertical-align:top;border-top:none;text-align:center;font-size:8.0pt;font-style:italic;'>Mixed</td>
  </tr>
  <tr style='mso-height-source:userset;height:20.5pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:bottom;border-top:none;font-size:7.0pt;'>9.&#160;No. of outlets .....</td>
	    <xsl:call-template name="FormPartBRow">
    	<xsl:with-param name="currRowNumber" select="9"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:26.5pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:bottom;border-top:none;font-size:7.0pt;'>10.&#160;Average daily attendance of outlets <br/>&#160;&#160;&#160;&#160;&#160;reported on line 9.....</td>
    	<xsl:call-template name="FormPartBRow">
    	<xsl:with-param name="currRowNumber" select="10"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART C</td>
  </tr>
  <tr style='mso-height-source:userset;height:47.0pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>REPORT IN OCTOBER/MARCH</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>FOR-PROFIT<br/>CENTERS<br/><br/>(A)</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>OUTSIDE<br/>SCH-HRS<br/>CARE CENTERS<br/>(B)</td>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>HEAD START<br/>CENTERS<br/>(C)</td>
    <td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;font-size:8.0pt;'>AT-RISK<br/>AFTER<br/>SCHOOL<br/>(D)</td>
    <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;font-size:8.0pt;'>EMERGENCY<br/>SHELTERS<br/><br/>(E)</td>
    <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;font-size:8.0pt;'>TOTAL<br/><br/><br/>(F)</td>
  </tr>
  <tr style='mso-height-source:userset;height:26.5pt;'> 
    <td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;font-weight:bold;text-align:center;mso-rotate:90;'>
		<span id="mydiv1" style="width:53.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PARTICIPATION
		</span>
    </td>
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>11.&#160;No. of institutions (see definition)</td>
	    <xsl:call-template name="FormPartCRow">
    	<xsl:with-param name="currRowNumber" select="11"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:26.5pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>12.&#160;No. of outlets.....</td>
	    <xsl:call-template name="FormPartCRow">
    	<xsl:with-param name="currRowNumber" select="12"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:26.5pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>13.&#160;Average daily attendance of outlets <br/>&#160;&#160;&#160;&#160;&#160;reported on line 12 .....</td>
	    <xsl:call-template name="FormPartCRow">
    	<xsl:with-param name="currRowNumber" select="13"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:15.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:bottom;border:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:left;font-size:7.0pt;'>I CERTIFY that this report is true and correct to the best of my knowledge and belief. </td>
  </tr>
  <tr style='mso-height-source:userset;height:22.5pt;'> 
    <td rowspan = "2" colspan="8" style='vertical-align:top;border-left:none;font-size:7.0pt;text-align:left;'>14.&#160;SIGNATURE</td>
	<td rowspan = "1" colspan="5" style='vertical-align:top;border-left:none;font-size:7.0pt;text-align:left;'>15.&#160;TITLE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:top;border-right:none;font-size:7.0pt;text-align:left;'>16.&#160;DATE SIGNED
		<br/>&#160;&#160;&#160;&#160;&#160;&#160;<span style='mso-number-format:"mm\/dd\/yy";font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/SignDate"/>
		</span>
    </td>    
  </tr>
  <tr style='mso-height-source:userset;height:22.5pt;'> 
    <td rowspan = "1" colspan="7" style='vertical-align:top;border-left:none;border-right:none;text-align:left;font-size:7.0pt;'>17.&#160;ADMINISTERING AGENCY</td>
  </tr>
  <tr style='mso-height-source:userset;height:24.5pt;'> 
    <td rowspan = "1" colspan="8" style='vertical-align:top;border-left:none;border-top:none;border-bottom:2.0pt solid #c0c0c0;text-align:left;font-size:7.0pt;'>STAMP&#160;DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/StampDate"/>
		</span>
    </td>
    <td rowspan = "1" colspan="5" style='vertical-align:top;border-left:none;border-right:none;border-top:none;border-bottom:2.0pt solid #c0c0c0;text-align:left;font-size:7.0pt;'>LAST UPDATED BY
		<br/><span style='text-align:left;font-weight:bold;'>
		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
		</span>
    </td>
     <td rowspan = "1" colspan="2" style='vertical-align:top;border-right:none;border-top:none;border-bottom:2.0pt solid #c0c0c0;text-align:left;font-size:7.0pt;'>LAST UPDATED ON
		<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:25.5pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-bottom:none;border-right:none;text-align:left;font-size:6.0pt;'>FORM FNS-44&#160;(08-11) Previous Editions Obsolete<br/>NDB Electronic Version</td>
    <td rowspan = "1" colspan="7" style='vertical-align:top;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:center;font-size:14.0pt;font-weight:bold;'>
      SBU
    </td>
    <td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		<br/>Page 1 of 3
    </td> 
  </tr>
  <tr style='mso-height-source:userset;height:21.0pt;'>
    <td rowspan = "1" colspan="2" style='vertical-align:top;border-top:none;border-left:none;border-bottom:none;border-right:none;text-align:left;font-size:6.0pt;'>
      
    </td>
    <td rowspan = "1" colspan="12" style='vertical-align:top;text-align:middle;font-size:8.0pt;'>
      NO FURTHER MONIES OR OTHER BENEFITS MAY BE PAID OUT UNDER THESE PROGRAMS UNLESS THIS REPORT IS COMPLETE AND FILED
      AS REQUESTED BY EXISTING REGULATIONS&#160;(7 C.F.R.226)
    </td>
    <td rowspan = "1" colspan="1" style='vertical-align:top;border-top:none;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
      
    </td>
  </tr>
<tr style='mso-height-source:userset;page-break-before:always;height:8.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
</tr>
  <tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border-top:2.0pt solid #c0c0c0;border-bottom:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:left;font-weight:bold;font-size:10.0pt;'>PART C (CONTINUED)</td>
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
	<td rowspan = "1" colspan="4" style='vertical-align:middle;border-left:none;border-bottom:none;text-align:center;font-size:8.0pt;'></td> 
    <td rowspan = "1" colspan="11" style='vertical-align:middle;border-left:none;border-right:none;text-align:center;font-size:8.0pt;'>ADULT DAY CARE</td>
  </tr>
  <tr style='mso-height-source:userset;height:32.0pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-top:none;text-align:center;font-weight:bold;font-size:8.0pt;'>REPORT IN OCTOBER/MARCH</td>
    <td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-top:none;text-align:center;font-weight:bold;font-size:8.0pt;'>FOR-PROFIT CENTERS<br/><br/>(A)</td>    
    <td rowspan = "1" colspan="5" style='vertical-align:top;border-left:none;border-top:none;text-align:center;font-weight:bold;font-size:8.0pt;'>ALL OTHER ADULT<br/>CARE CENTERS<br/>(B)</td>
    <td rowspan = "1" colspan="2" style='vertical-align:top;border-right:none;border-top:none;text-align:center;font-weight:bold;font-size:8.0pt;'>TOTAL<br/><br/>(C)</td>
  </tr>
  <tr style='mso-height-source:userset;height:24.5pt;'> 
    <td rowspan = "3" colspan="1" style='font-weight:bold;vertical-align:middle;border-left:none;mso-rotate:90;text-align:center;'>
		<span id="mydiv1" style="width:53.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PARTICIPATION
		</span>
    </td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-left:none;text-align:left;font-size:7.0pt;'>18.&#160;No. of institutions (see definition)</td>
	    <xsl:call-template name="FormPartCCRow">
    	<xsl:with-param name="currRowNumber" select="18"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:24.5pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>19.&#160;No. of outlets.....</td>
	    <xsl:call-template name="FormPartCCRow">
    	<xsl:with-param name="currRowNumber" select="19"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:24.5pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;text-align:left;font-size:7.0pt;'>20.&#160;Average daily attendance of outlets <br/>&#160;&#160;&#160;&#160;&#160;reported on line 19 .....</td>
	    <xsl:call-template name="FormPartCCRow">
    	<xsl:with-param name="currRowNumber" select="20"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:bottom;border-left:none;border-bottom:none;text-align:center;font-weight:bold;font-size:8.0pt;'>REPORT MONTHLY</td>
    <td rowspan = "1" colspan="12" style='vertical-align:middle;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART D - COMMODITY DATA</td>
  </tr>
  <tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="3" style='vertical-align:top;border-left:none;border-top:none;text-align:center;font-size:8.0pt;'>(Complete Only for 90-Day Report)</td>
    <td rowspan = "1" colspan="3" style='vertical-align:middle;border-top:none;text-align:center;font-weight:bold;'>CHILD CARE CENTERS</td>
    <td rowspan = "1" colspan="4" style='vertical-align:middle;border-top:none;text-align:center;font-weight:bold;'>DAY CARE HOMES</td>
    <td rowspan = "1" colspan="4" style='vertical-align:middle;border-top:none;text-align:center;font-weight:bold;'>ADULT DAY CARE</td>
    <td rowspan = "2" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-weight:bold;'>G.&#160;TOTAL</td>
  </tr>
  <tr style='mso-height-source:userset;height:36.8pt;'> 
	<td rowspan = "2" colspan="3" style='vertical-align:top;border-left:none;border-top:none;text-align:left;font-size:7.0pt;'>21.&#160;If State agency receives only cash in lieu<br/>
	&#160;&#160;&#160;&#160;&#160;USDA Foods, mark an "X" in Col. A.<br/>
	&#160;&#160;&#160;&#160;&#160;If not, report in Cols. A thru G the total<br/>
	&#160;&#160;&#160;&#160;&#160;number of lunches and suppers served<br/>
	&#160;&#160;&#160;&#160;&#160;during the month in centers and homes<br/>
	&#160;&#160;&#160;&#160;&#160;receiving USDA Foods assistance (report<br/>
	&#160;&#160;&#160;&#160;&#160;actual data).</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>A.&#160;CASH-IN-LIEU ASSIST- ANCE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>B.&#160;ENTITLEMENT<br/>USDA FOODS<br/>ASSISTANCE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>C.&#160;CASH-<br/>IN-LIEU<br/>ASSIST-<br/>ANCE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>D.&#160;ENTITLEMENT<br/>USDA FOODS<br/>ASSISTANCE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>E.&#160;CASH-&#160;&#160;<br/>IN-LIEU<br/>ASSIST-<br/>ANCE</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>F.&#160;ENTITLEMENT<br/>USDA FOODS<br/>ASSISTANCE</td>
   </tr>
   <tr style='mso-height-source:userset;height:29.8pt;'> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
	    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=21]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
	    
	</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=21]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=21]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=21]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=21]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:right;color:blue;font-weight:bold;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=21]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;text-align:right;border-right:none;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=21]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
	</td>
   </tr>
   <tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART E (Complete Monthly)</td>
  </tr>
  <tr style='mso-height-source:userset;height:15.0pt;'>
    <td rowspan = "3" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;'>MEAL TYPE</td>
    <td rowspan = "2" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;'>
      (A)&#160;CHILD CARE<br/>CENTERS
    </td>
    <td rowspan = "1" colspan="5" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;'>(B)&#160; DAY CARE HOMES</td>
    <td rowspan = "3" colspan="1" style='vertical-align:middle;text-align:center;font-size:8.0pt;'>
      (C)&#160;ADULT<br/>DAY<br/>CARE
    </td>
    <td rowspan = "3" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-size:8.0pt;'>
      (D)&#160;TOTAL <br/><span style="font-size:6.2pt">Sum of Cols. A1 + B + C</span>  
    </td>
  </tr>
  <tr style='mso-height-source:userset;height:15.0pt;'>
    <td rowspan = "2" colspan="1" style='vertical-align:middle;text-align:center;font-size:8.0pt;'>TIER I</td>
    <td rowspan = "1" colspan="4" style='vertical-align:middle;text-align:center;font-size:8.0pt;'>TIER II</td>
  </tr>
  <tr style='mso-height-source:userset;height:19.0pt;'>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>
      (A1) ALL,<br/> Inc. At-Risk
    </td>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>
      (A2) At- <br/>Risk Only
    </td>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>HIGHER</td>
    <td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>LOWER</td>
  </tr>

   <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan="9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-family:Arial;font-weight:bold;'>
		<span style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		BREAKFAST
		</span>
	</td>  	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-family:Arial;font-weight:bold;'>
		<span style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		FREE
		</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>22</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="22"/>
    	</xsl:call-template>	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
   	 <td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>23</td>	
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="23"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>24</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="24"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-family:Arial;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>25</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="25"/>
    	</xsl:call-template> 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>26</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="26"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>27</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="27"/>
    	</xsl:call-template> 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-family:Arial;font-weight:bold;'>
		<span style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>28</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="28"/>
    	</xsl:call-template>	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>29</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="29"/>
    	</xsl:call-template> 
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>30</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="30"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;mso-rotate:90;'>
		<span id="mydiv1" style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		LUNCHES
		</span>
	</td> 	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		FREE
		</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>31</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="31"/>
    	</xsl:call-template>     	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>32</td>
 	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="32"/>
    	</xsl:call-template>   
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>33</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="33"/>
    	</xsl:call-template>     	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>34</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="34"/>
    	</xsl:call-template>    	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>35</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="35"/>
    	</xsl:call-template>    
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
   	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>36</td> 	
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="36"/>
    	</xsl:call-template>     	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td> 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>37</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="37"/>
    	</xsl:call-template>    	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>38</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="38"/>
    	</xsl:call-template>   
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>39</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="39"/>
    	</xsl:call-template>    	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;mso-rotate:90;border-bottom:2.0pt solid #c0c0c0;'>
		<span id="mydiv1" style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		SUPPERS
		</span>
	</td>  	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		FREE
		</span>
	</td> 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>40</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="40"/>
    	</xsl:call-template>         	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>41</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="41"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>42</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="42"/>
    	</xsl:call-template>  	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>43</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="43"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>44</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="44"/>
    	</xsl:call-template> 
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>45</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="45"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;border-bottom:2.0pt solid #c0c0c0;'>
		<span id="mydiv1" style="width:42.0pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>46</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="46"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>47</td>
   	 	<xsl:call-template name="FormPartE1Row">
    	<xsl:with-param name="currRowNumber" select="47"/>
    	</xsl:call-template> 
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-bottom:2.0pt solid #c0c0c0;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-bottom:2.0pt solid #c0c0c0;border-left:none;text-align:right;font-size:8.0pt;'>48</td>
	<td rowspan = "1" colspan="2" style='text-align:right;vertical-align:middle;border-bottom:2.0pt solid #c0c0c0;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=48]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
	</td>
	<td rowspan = "1" colspan="2" style='background:#d3d3d3;mso-pattern:auto none;border-bottom:2.0pt solid #c0c0c0;'>
	</td>
	<td rowspan = "1" colspan="1" style='background:#d3d3d3;mso-pattern:auto none;border-bottom:2.0pt solid #c0c0c0;'>
	</td>
    <td rowspan = "1" colspan="2" style='background:#d3d3d3;mso-pattern:auto none;border-bottom:2.0pt solid #c0c0c0;'>
	</td>
    <td rowspan = "1" colspan="2" style='background:#d3d3d3;mso-pattern:auto none;border-bottom:2.0pt solid #c0c0c0;'>
    </td>
	<td rowspan = "1" colspan="1" style='text-align:right;vertical-align:middle;border-bottom:2.0pt solid #c0c0c0;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=48]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="1" style='text-align:right;vertical-align:middle;border-right:none;border-bottom:2.0pt solid #c0c0c0;'>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=48]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
   </td>
</tr>
<tr style='mso-height-source:userset;height:25.5pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-bottom:none;border-right:none;text-align:left;font-size:6.0pt;'>FORM FNS-44&#160;(08-11) Previous Editions Obsolete<br/>NDB Electronic Version</td>
	<td rowspan = "1" colspan="11" style='vertical-align:top;border-left:none;border-bottom:none;border-top:none;border-right:none;text-align:right;font-size:6.0pt;'>
	Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		<br/>Page 2 of 3
    </td> 
</tr>
<tr style='mso-height-source:userset;page-break-before:always;height:8.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
</tr>
<tr style='mso-height-source:userset;height:14.0pt;'> 
    <td rowspan = "1" colspan="15" style='vertical-align:middle;border-top:2.0pt solid #c0c0c0;border-bottom:1.2pt solid #c0c0c0;border-left:none;border-right:none;text-align:center;font-weight:bold;font-size:10.0pt;'>PART E (Complete Monthly)</td>
</tr>
<tr style='mso-height-source:userset;height:17.0pt;'> 
	<td rowspan = "3" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;'>MEAL TYPE</td>
	<td rowspan = "2" colspan="4" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;'>(A) CHILD CARE<br/>CENTERS</td>
	<td rowspan = "1" colspan="5" style='vertical-align:middle;border-left:none;text-align:center;font-size:8.0pt;'>(B) DAY CARE HOMES</td>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;text-align:center;font-size:8.0pt;'>(C) ADULT<br/>DAY<br/>CARE</td>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-right:none;text-align:center;font-size:8.0pt;'>(D) TOTAL<br/>
	<span style="font-size:6.2pt">Sum of Cols. A1 + B + C</span></td>
</tr>
<tr style='mso-height-source:userset;height:17.0pt;'>
	<td rowspan = "2" colspan="1" style='vertical-align:middle;text-align:center;font-size:8.0pt;'>TIER I</td>
	<td rowspan = "1" colspan="4" style='vertical-align:middle;text-align:center;font-size:8.0pt;'>TIER II</td> 
</tr>
<tr style='mso-height-source:userset;height:19.0pt;'>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>(A1) ALL,<br/> Inc. At-Risk</td>  
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>(A2) At- <br/>Risk Only</td>
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>HIGHER</td>  
	<td rowspan = "1" colspan="2" style='vertical-align:middle;text-align:center;font-size:7.0pt;'>LOWER</td>  
</tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "9" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;font-weight:bold;mso-rotate:90;'>
		<span id="mydiv1" style="width:139.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		SNACKS
		</span>
	</td>  	
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		FREE
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>49</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="49"/>
    	</xsl:call-template>     	 	
 </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>50</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="50"/>
    	</xsl:call-template>     	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>51</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="51"/>
    	</xsl:call-template>   	 	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		REDUCED
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>52</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="52"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>53</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="53"/>
    	</xsl:call-template>   
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
  <td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>54</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="54"/>
    	</xsl:call-template>   	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "3" colspan="1" style='vertical-align:middle;border-left:none;text-align:center;mso-rotate:90;font-weight:bold;'>
		<span id="mydiv1" style="width:42.pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		PAID
		</span>
	</td> 		
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ACTUAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>55</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="55"/>
    	</xsl:call-template>   	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>ESTIMATED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>56</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="56"/>
    	</xsl:call-template>  
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-right:none;text-align:left;font-size:8.0pt;'>TOTAL</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>57</td>
   	 	<xsl:call-template name="FormPartE2Row">
    	<xsl:with-param name="currRowNumber" select="57"/>
    	</xsl:call-template>   	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;border-right:none;border-left:none;text-align:left;font-size:8.0pt;'>TOTAL MEALS FREE</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>58</td>
   	 	<xsl:call-template name="FormPartE3Row">
    	<xsl:with-param name="currRowNumber" select="58"/>
    	</xsl:call-template>  	
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
	<td rowspan = "1" colspan="3" style='vertical-align:middle;border-right:none;border-left:none;text-align:left;font-size:8.0pt;'>TOTAL MEALS REDUCED</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>59</td>
   	 	<xsl:call-template name="FormPartE3Row">
    	<xsl:with-param name="currRowNumber" select="59"/>
    	</xsl:call-template>
  </tr>
  <tr style='mso-height-source:userset;height:16.0pt;'>
  <td rowspan = "1" colspan="3" style='vertical-align:middle;border-right:none;border-left:none;text-align:left;font-size:8.0pt;'>TOTAL MEALS PAID</td>  	 	
	<td rowspan = "1" colspan="1" style='vertical-align:middle;border-left:none;text-align:right;font-size:8.0pt;'>60</td>
   	 	<xsl:call-template name="FormPartE3Row">
    	<xsl:with-param name="currRowNumber" select="60"/>
    	</xsl:call-template> 	
  </tr>
  <tr style='mso-height-source:userset;height:38pt;'>
<td colspan="11" rowspan="1" style='text-align:left;
border-left:none;border-right:none;vertical-align:top;border-bottom-width:2.0pt;'>
61. REMARKS<br/>&#160;&#160;&#160;&#160;&#160;     <xsl:value-of select = "/Submissions/Submission/Remarks"/>
</td>
</tr>

  <tr style='mso-height-source:userset;height:25.5pt;'> 
    <td rowspan = "1" colspan="4" style='vertical-align:top;border-left:none;border-bottom:none;border-right:none;border-top:2.0pt solid #c0c0c0;text-align:left;font-size:6.0pt;'>FORM FNS-44&#160;(08-11) Previous Editions Obsolete<br/>NDB Electronic Version</td>
	<td rowspan = "1" colspan="11" style='vertical-align:top;border-left:none;border-bottom:none;border-top:2.0pt solid #c0c0c0;border-right:none;text-align:right;font-size:6.0pt;'>
	Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		<br/>Page 3 of 3
    </td> 
 </tr>
</table>
</body>
</html>
</xsl:template>
<!--			 FormPartARow 						-->
	<xsl:template name="FormPartARow">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="3" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="3">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    </xsl:template>
    <!--			 FormPartBRow 						-->
	<xsl:template name="FormPartBRow">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="2" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;color:blue;font-weight:bold;border-top:none;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;border-top:none;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
    
    </td>
    </xsl:template>
   <!--			 FormPartCRow 						-->
	<xsl:template name="FormPartCRow">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="3" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="3">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="1" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
   </td>
   </xsl:template>
   <!--			 FormPartCCRow 						-->
	<xsl:template name="FormPartCCRow">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="4" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="5">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<!--<td rowspan = "1" colspan="3">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>-->
	<td rowspan = "1" colspan="2" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
   </td>
  </xsl:template>
   <!--			 FormPartE1Row(row22-47 not include row 48) 						-->
  <xsl:template name="FormPartE1Row">
    <xsl:param name="currRowNumber"/>
  
    <xsl:choose>
      <xsl:when test="$currRowNumber=22 or $currRowNumber=31 or $currRowNumber=40 or $currRowNumber=49 or $currRowNumber=58">
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
        </td>
      </xsl:when>
      <xsl:when test="$currRowNumber=23 or $currRowNumber=32 or $currRowNumber=41 ">
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'"  />
          </xsl:attribute>
          
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
        </td>
      </xsl:when>
      <xsl:when test="$currRowNumber=24 or $currRowNumber=33 or $currRowNumber=42 or $currRowNumber=58 ">
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'"  />
          </xsl:attribute>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
        </td>
      </xsl:when>
      <xsl:when test="$currRowNumber=25 or $currRowNumber=26 or $currRowNumber=28 or $currRowNumber=29 or $currRowNumber=34 or $currRowNumber=35 or $currRowNumber=37 or $currRowNumber=38 or $currRowNumber=43 or $currRowNumber=44 or $currRowNumber=46 or $currRowNumber=47 ">
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>

        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>

        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>

        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>

        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
        </td>
      </xsl:when>
      <xsl:otherwise>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>
          
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>
          
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>
          
        </td>
        <td rowspan = "1" colspan="2" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
          </xsl:attribute>
          
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
        </td>
        <td rowspan = "1" colspan="1" style='border-right:none;'>
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
        </td>
      </xsl:otherwise>
    </xsl:choose>
  </xsl:template>

 <!--			 FormPartE2Row (row49-57)						-->
	<xsl:template name="FormPartE2Row">
	<xsl:param name="currRowNumber"/>
	<xsl:choose>
    <xsl:when test="$currRowNumber=51 or $currRowNumber=54 or $currRowNumber=57">
		<td rowspan = "1" colspan="2" >
			<xsl:attribute name="style">
			<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
			</xsl:attribute>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
		</td>
    </xsl:when>
    <xsl:otherwise>
		<td rowspan = "1" colspan="2" >
			<xsl:attribute name="style">
			<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
			</xsl:attribute>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
		</td>
    </xsl:otherwise>
    </xsl:choose>
    <xsl:choose>
    <xsl:when test="$currRowNumber=49">
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="2" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    </xsl:when>
    <xsl:when test="$currRowNumber=51 or $currRowNumber=50">
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
	    </xsl:attribute>
		<!--<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>-->
    </td>
	<td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="2" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
    </td>
    </xsl:when>
    <xsl:otherwise>
    <td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
	    </xsl:attribute>
    </td>
	<td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
	    </xsl:attribute>
    </td>
    <td rowspan = "1" colspan="2" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
		</xsl:attribute>
    </td>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
	    </xsl:attribute>
    </td>
    </xsl:otherwise>
    </xsl:choose>
    <xsl:choose>
    <xsl:when test="$currRowNumber=51 or $currRowNumber=54 or $currRowNumber=57">
		<td rowspan = "1" colspan="1">
			<xsl:attribute name="style">
	    		<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
			</xsl:attribute>
			<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
		</td>
    </xsl:when>
    <xsl:otherwise>
    	<td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
		 </td>
	</xsl:otherwise>
    </xsl:choose>
    <td rowspan = "1" colspan="1" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
   </td>
  </xsl:template>
   <!--			 FormPartE3Row (row58-60)						-->
	<xsl:template name="FormPartE3Row">
	<xsl:param name="currRowNumber"/>
	<td rowspan = "1" colspan="2" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=1]/@Value,'#,##0','number')"/>
    </td>
  	<xsl:choose>
    <xsl:when test="$currRowNumber=58">
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=2]/@Value,'#,##0','number')"/>
    </td>
	<td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'text-align:right;vertical-align:middle;'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=3]/@Value,'#,##0','number')"/>
    </td>
    <td rowspan = "1" colspan="2" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=4]/@Value,'#,##0','number')"/>
    </td>
      <td rowspan = "1" colspan="2" >
        <xsl:attribute name="style">
          <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
        </xsl:attribute>
        <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=5]/@Value,'#,##0','number')"/>
      </td>
	</xsl:when> 
	<xsl:otherwise>
	<td rowspan = "1" colspan="2">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
	    </xsl:attribute>
     </td>
	<td rowspan = "1" colspan="1">
		<xsl:attribute name="style">
	    	<xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
	    </xsl:attribute>
     </td>
    <td rowspan = "1" colspan="2" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
		</xsl:attribute>
     </td>
    <td rowspan = "1" colspan="2">
      <xsl:attribute name="style">
        <xsl:value-of select="'background:#d3d3d3;mso-pattern:auto none;'" />
      </xsl:attribute>
    </td>
	</xsl:otherwise>
    </xsl:choose>	
	<td rowspan = "1" colspan="1" >
		<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
		</xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=6]/@Value,'#,##0','number')"/>
    </td>
	 <td rowspan = "1" colspan="1" style='border-right:none;'>
    	<xsl:attribute name="style">
	    <xsl:value-of select="'text-align:right;vertical-align:middle;border-right:none'" />
	    </xsl:attribute>
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder=7]/@Value,'#,##0','number')"/>
   </td>
  
  </xsl:template>
  	
 </xsl:stylesheet>