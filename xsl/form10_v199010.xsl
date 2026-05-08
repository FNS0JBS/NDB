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
<xsl:decimal-format name="number" decimal-separator="." NaN=" " grouping-separator=","/>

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
	margin:.75in .0in .5in .0in;
	mso-horizontal-page-align: center;
	mso-header-margin:0in;
	mso-footer-margin:0in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:541.0pt}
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
          &lt;x:Scale>98&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
      &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>44&lt;/x:Row>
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
          &lt;x:Scale>98&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
      &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      &lt;x:RowBreak>
       &lt;x:Row>44&lt;/x:Row>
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
<col style="mso-width-source:userset;width:22.6pt"/>
<col style="mso-width-source:userset;width:100.3pt"/>
<col style="mso-width-source:userset;width:57.5pt"/>
<col style="mso-width-source:userset;width:31.1pt"/>
<col style="mso-width-source:userset;width:28.8pt"/>
<col style="mso-width-source:userset;width:16.9pt"/>
<col style="mso-width-source:userset;width:16.9pt"/>
<col style="mso-width-source:userset;width:31.8pt"/>
<col style="mso-width-source:userset;width:28.0pt"/>
<col style="mso-width-source:userset;width:14.9pt"/>
<col style="mso-width-source:userset;width:50.8pt"/>
<col style="mso-width-source:userset;width:33.7pt"/>  
<col style="mso-width-source:userset;width:12.1pt"/>
<col style="mso-width-source:userset;width:14.1pt"/>
<col style="mso-width-source:userset;width:37.7pt"/>
<col style="mso-width-source:userset;width:43.8pt"/>  
  
  
  <tr style='mso-height-source:userset;height:8.0pt;'> 
    <td colspan="16" style='font-size:6.0pt;font-weight:bold;border-left:none;border-right:none;
     border-bottom:2.0pt solid;border-top:none;text-align:right;'> 
      FORM APPROVED OMB NO. 0584-0002
    </td>
  </tr>
   
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" style='font-size:8.0pt;border-left:none;font-weight:bold;
     border-bottom:none;text-align:center;'> 
      U.S. DEPARTMENT OF AGRICULTURE
    </td>
    <td colspan="8" style='font-size:8.0pt;border-bottom:none;'> 
      1. STATE
    </td>
    <td colspan="5" style='font-size:8.0pt;border-bottom:none;border-right:none'> 
      4. TYPE OF SUBMISSION
    </td> 
  </tr>
  
  
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" style='font-size:7.0pt;border-left:none;
     border-bottom:none;border-top:none;text-align:center;'> 
      FOOD AND NUTRITION SERVICE
    </td>
    <td colspan="8" rowspan="3" style='font-size:6.0pt;font-weight:bold;vertical-align:middle;border-top:none;'>  
   	<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@FiscalYear) > 0">
    &#160;&#160;&#160;&#160; <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/> &#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/><br/>
    &#160;&#160;&#160;&#160; <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> 
    <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
		<br/>&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/>
	</xsl:if>
	<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
		<br/>&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/>
	</xsl:if>
	<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City) > 0" >
	<br/>&#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>,&#160;
	</xsl:if>
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
	<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
		&#160;&#160; - <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/> 	
	</xsl:if>
	</xsl:if>
    </td>
    <td colspan="5" style='font-size:8.0pt;border-top:none;border-bottom:none;border-right:none;'> 
      &#160;&#160;&#160;&#160;&#160;("x" ONE) 
    </td> 
  </tr>
  
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" style='font-size:8.0pt;border-left:none;
     border-bottom:none;border-top:none;'> 
      
    </td>
    <td colspan="5" style='font-size:8.0pt;border-top:none;border-bottom:none;border-right:none;'> </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" rowspan="3" style='font-size:11.0pt;text-align:center;font-weight:bold;border-left:none;border-bottom:none;border-top:none;vertical-align:middle;text-align:center;'> 
      REPORT OF SCHOOL <BR/>PROGRAM OPERATIONS 
    </td>
       
    <xsl:variable name="test" select="/Submissions/Submission/SubmissionType/@SubmissionTypeId"/>
    <xsl:choose>
    <xsl:when test="$test='30D'">
     
      <td colspan="5" rowspan="7" style='vertical-align:top;border-right:none;border-bottom:none;border-top:none;
      font-size:8.0pt;'>
       &#160;&#160;&#160;&#160;&#160;A.&#160;
       <span style='text-decoration:underline;font-weight:bold;font-size:8.0pt;'>&#160;&#160;X&#160;&#160;&#160;</span>
       30 - Day,&#160;  Revision 
       <span style='font-weight:bold;font-size:8.0pt;'>  
        <xsl:value-of select="/Submissions/Submission/Revision"/></span>
       
        
        <br/><br/>&#160;&#160;&#160;&#160;&#160;B.&#160; ____&#160; 60 - Day 
        <br/><br/>&#160;&#160;&#160;&#160;&#160;C.&#160; ____&#160; 90 - Day 
        <br/><br/>&#160;&#160;&#160;&#160;&#160;D.&#160; ____&#160; Closeout
        
      </td>  
    </xsl:when>
    
   <xsl:when test="$test='60D'">
      <td colspan="5" rowspan="7" style='vertical-align:top;border-right:none;border-bottom:none;border-top:none;
       font-size:8.0pt;'>&#160;&#160;&#160;&#160;&#160;A.&#160; ____&#160; 30 - Day 
       <br/><br/>&#160;&#160;&#160;&#160;&#160;B.&#160;
       <span style='text-decoration:underline;font-weight:bold;font-size:8.0pt;'>&#160;&#160;X&#160;&#160;&#160;</span>
       60 - Day,&#160;  Revision 
       <span style='font-weight:bold;font-size:8.0pt;'>  
        <xsl:value-of select="/Submissions/Submission/Revision"/></span>
       
        
        <br/><br/>&#160;&#160;&#160;&#160;&#160;C.&#160; ____&#160; 90 - Day 
        <br/><br/>&#160;&#160;&#160;&#160;&#160;D.&#160; ____&#160; Closeout
     </td>  
    </xsl:when>
    
    <xsl:when test="$test='90D'">
      <td colspan="5" rowspan="7" style='vertical-align:top;border-right:none;border-bottom:none;border-top:none;
      font-size:8.0pt;'>
       &#160;&#160;&#160;&#160;&#160;A.&#160; ____&#160; 30 - Day 
       <br/><br/>&#160;&#160;&#160;&#160;&#160;B.&#160; ____&#160; 60 - Day 
      
      
       <br/><br/>&#160;&#160;&#160;&#160;&#160;C.&#160;
       <span style='text-decoration:underline;font-weight:bold;font-size:8.0pt;'>&#160;&#160;X&#160;&#160;&#160;</span>
       &#160;90 - Day,&#160;  Revision 
       <span style='font-weight:bold;font-size:8.0pt;'>  
        <xsl:value-of select="/Submissions/Submission/Revision"/></span>
       
       
        <br/><br/>&#160;&#160;&#160;&#160;&#160;D.&#160; ____&#160; Closeout
     </td>  
    </xsl:when>
    
    <xsl:when test="$test='CLOSE'">
      <td colspan="5" rowspan="7" style='vertical-align:top;border-right:none;border-bottom:none;border-top:none;
       font-size:8.0pt;'>
       &#160;&#160;&#160;&#160;&#160;A.&#160; ____&#160; 30 - Day 
       <br/><br/>&#160;&#160;&#160;&#160;&#160;B.&#160; ____&#160; 60 - Day 
       <br/><br/>&#160;&#160;&#160;&#160;&#160;C.&#160; ____&#160; 90 - Day 
      
      
       <br/><br/>&#160;&#160;&#160;&#160;&#160;D.&#160;
       <span style='text-decoration:underline;font-weight:bold;font-size:8.0pt;'>&#160;&#160;X&#160;&#160;&#160;</span>
       Closeout,&#160;  Revision 
       <span style='font-weight:bold;font-size:8.0pt;'>  
        <xsl:value-of select="/Submissions/Submission/Revision"/></span>
       
      
     </td>  
    </xsl:when>
    <xsl:otherwise>
      <td colspan="5" rowspan="7" style='vertical-align:top;border-right:none;border-bottom:none;border-top:none;font-size:8.0pt;'>
       &#160;&#160;&#160;&#160;&#160;A.&#160; ____&#160; 30 - Day 
       <br/><br/>&#160;&#160;&#160;&#160;&#160;B.&#160; ____&#160; 60 - Day 
       <br/><br/>&#160;&#160;&#160;&#160;&#160;C.&#160; ____&#160; 90 - Day 
       <br/><br/>&#160;&#160;&#160;&#160;&#160;D.&#160; ____&#160; Closeout 
     </td>  
    </xsl:otherwise>
    </xsl:choose>
  </tr>
  
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="8" style='font-size:8.0pt;border-bottom:none;'> 
      2. CALENDAR YEAR
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:30.0pt;'> 
    <td colspan="8" style='font-size:8.0pt;font-weight:bold;text-align:left;
     vertical-align:middle;border-top:none;'>&#160;&#160;&#160;
     <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@CalendarYear"/>
     <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@CalendarYear"/>
     <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@CalendarYear"/>

    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" style='font-size:7.5pt;border-left:none;
     border-bottom:none;border-top:none;'> 
      STATE AGENCY: Submit report according to the
    </td>
    <td colspan="8" style='font-size:8.0pt;border-top:none;border-bottom:none;'> 
      3. MONTH
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" style='font-size:7.5pt;border-left:none;
     border-bottom:none;border-top:none;'> 
      instructions 30 and 90 days following the month
    </td>
    <td colspan="8" rowspan="2" style='font-size:8.0pt;font-weight:bold;text-align:left;
     vertical-align:middle;border-top:none;border-bottom:none'>&#160;&#160;&#160;
     <xsl:value-of select="substring-before(/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@Description,' ')"/>
    </td>   
  </tr>
 
  <tr style='mso-height-source:userset;height:10.5pt;'> 
    <td colspan="3" style='font-size:7.5pt;border-left:none;
     border-bottom:none;border-top:none;'> 
      being reported. 
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:8.6pt;'> 
    <td colspan="3" style='font-size:7.5pt;border-left:none;
     border-bottom:none;border-top:none;'> 
      
    </td>
    <td colspan="8" style='font-size:7.0pt;border-top:none;border-bottom:none;'> 
      
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:15.6pt;'> 
    <td colspan="16" style='font-size:9.0pt;text-align:center;font-weight:bold;border-top:1.2pt solid;border-left:none;border-right:none;'> 
      PART A - (Complete Monthly)
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:24.1pt;'> 
    <td colspan="3" style='font-size:7.0pt;text-align:center;bold;border-left:none;border-bottom:none'> 
      ITEM 
    </td> 
    <td style='font-size:7.0pt;font-weight:bold;text-align:center;border-bottom:none'> 
      FOR<br/>FNS
    </td>
    <td colspan="12" style='font-size:8.0pt;text-align:center;border-right:none;vertical-align:middle;
      border-bottom:none'> 
      NUMBER OF MEALS AND HALF-PINTS SERVED
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:24.5pt;'> 
    <td colspan="3" style='font-size:7.0pt;text-align:center;font-style:italic;border-left:none;border-top:none;'> 
      (Include Residential Child Care Institutions<br/>(RCCI's) In Items 5 thru 8.) 
    </td> 
    
    <td style='font-size:7.0pt;text-align:center;border-top:none;font-weight:bold;'> 
      USE<br/>ONLY
    </td>
  
    <td colspan="3" style='font-size:7.0pt;text-align:center;vertical-align:top;font-weight:bold;'> 
      PAID<br/>(A)
    </td>
 
    <td colspan="2" style='font-size:7.0pt;text-align:center;vertical-align:top;font-weight:bold;'> 
      FREE<br/>(B)
    </td>       
    
    <td colspan="2" style='font-size:7.0pt;text-align:center;vertical-align:top;font-weight:bold;'> 
      REDUCED PRICE<br/>(C)
    </td> 
   
    <td colspan="3" style='font-size:7.0pt;text-align:center;vertical-align:top;font-weight:bold;'> 
     TOTAL<br/>(D)
    </td>  
   
    <td colspan="2" style='font-size:7.0pt;text-align:center;border-right:none;vertical-align:top;font-weight:bold;'> 
      AVERAGE DAILY MEALS<br/>(E)
    </td>  
  </tr>
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-weight:bold;border-left:none;border-top:none;
     border-bottom:none'> 
      5. NATIONAL SCHOOL LUNCH<br/>&#160;&#160;&#160;&#160;PROGRAM
    </td> 
    
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
  
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'5aA'"/> 
	</xsl:call-template>  

  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;border-left:none;border-top:none;border-bottom:none'> 
      a. Total lunches served in the<br/>&#160;&#160;&#160;&#160;NSLP
    </td> 
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'5aE'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-style:italic;border-left:none;border-top:none;'> 
      (Include all lunches reported in 5b)
    </td> 
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
     <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="Id" select="'5aT'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" rowspan="3" style='font-size:7.0pt;font-weight:bold;border-left:none;border-top:none;vertical-align:middle;'> 
     b. Lunches served in school food<br/>&#160;&#160;&#160;authorities that qualify the <br/>&#160;&#160;&#160;&#160;state for additional payment
    </td> 
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
     <xsl:call-template name="printOnlyFourth">
        	<xsl:with-param name="Id" select="'5bA'"/> 
        	<xsl:with-param name="Flag" select="0"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
     <xsl:call-template name="printOnlyFourth">
        	<xsl:with-param name="Id" select="'5bE'"/> 
        	<xsl:with-param name="Flag" select="0"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
     <xsl:call-template name="printOnlyFourth">
        	<xsl:with-param name="Id" select="'5bT'"/> 
        	<xsl:with-param name="Flag" select="1"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2"  rowspan="3" style='font-size:7.0pt;border-left:none;border-top:none;vertical-align:middle;'> 
      c. After school meal<br/>&#160;&#160;&#160;&#160;supplements served in<br/>
      &#160;&#160;&#160;&#160;eligible schools
    </td> 
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'5cA'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
  
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'5cE'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
  
     <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="Id" select="'5cT'"/> 
	</xsl:call-template>  
  </tr>
  
  
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-weight:bold;border-left:none;;
     border-bottom:none'> 
      6. SCHOOL BREAKFAST<br/>&#160;&#160;&#160;&#160;PROGRAM
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
  
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'6A'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;border-left:none;border-top:none;border-bottom:none'> 
       
    </td> 
         <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>

     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'6E'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-style:italic;border-left:none;border-top:none;'> 
      (Include schools with severe need)
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
  
     <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="Id" select="'6T'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-weight:bold;border-left:none;;
     border-bottom:none'> 
      7. SCHOOL BREAKFAST<br/>&#160;&#160;&#160;&#160;PROGRAM
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
  
     <xsl:call-template name="printOnlyFirst">
        	<xsl:with-param name="Id" select="'7A'"/> 
	</xsl:call-template>  
 
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;border-left:none;border-top:none;border-bottom:none'> 
       
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
  
     <xsl:call-template name="printOnlyFirst">
        	<xsl:with-param name="Id" select="'7E'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-style:italic;border-left:none;border-top:none;'> 
      (Severe need only)
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
  
     <xsl:call-template name="printBlackOnlyFirst">
        	<xsl:with-param name="Id" select="'7T'"/> 
	</xsl:call-template>  
  </tr>
 
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-weight:bold;border-left:none;;
     border-bottom:none'> 
      8. COMMODITY SCHOOLS
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
  
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'8A'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;border-left:none;border-top:none;border-bottom:none'> 
       
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
  
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'8E'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-style:italic;border-left:none;border-top:none;'> 
      (Lunches only)
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
  
     <xsl:call-template name="printBlackRow">
        	<xsl:with-param name="Id" select="'8T'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;font-weight:bold;border-left:none;;
     border-bottom:none'> 
      9. SPECIAL MILK PROGRAM
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
  
     <xsl:call-template name="printTwoEmpty">
        	<xsl:with-param name="Id" select="'9aA'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" rowspan="2" style='font-size:7.0pt;border-left:none;border-top:none;border-bottom:none;'> 
      a. Schools <br/>(Include Residential Child Care<br/>Institutions)
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
  
     <xsl:call-template name="printTwoEmpty">
        	<xsl:with-param name="Id" select="'9aE'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
  
     <xsl:call-template name="printBlackTwoEmpty">
        	<xsl:with-param name="Id" select="'9aT'"/> 
	</xsl:call-template>  
  </tr>
  
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" rowspan="3" style='font-size:7.0pt;border-left:none;vertical-align:middle;'> 
      b. Nonresidential Child Care<br/>&#160;&#160;&#160;&#160;Institutions
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
  
     <xsl:call-template name="printTwoEmpty">
        	<xsl:with-param name="Id" select="'9bA'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
  
     <xsl:call-template name="printTwoEmpty">
        	<xsl:with-param name="Id" select="'9bE'"/> 
	</xsl:call-template>  
 </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
  
     <xsl:call-template name="printBlackTwoEmpty">
        	<xsl:with-param name="Id" select="'9bT'"/> 
	</xsl:call-template>  
  </tr>
  
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;border-left:none;border-bottom:none;'> 
       
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ACTUAL
    </td>
  
     <xsl:call-template name="printTwoEmpty">
        	<xsl:with-param name="Id" select="'9cA'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;border-left:none;border-top:none;border-bottom:none'> 
      c. Summer camps
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      ESTIMATED
    </td>
  
     <xsl:call-template name="printTwoEmpty">
        	<xsl:with-param name="Id" select="'9cE'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:16.5pt;'> 
    <td colspan="2" style='font-size:7.0pt;border-left:none;border-top:none;'> 
       
    </td> 
    
     <td style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      TOTAL
    </td>
  
     <xsl:call-template name="printBlackTwoEmpty">
        	<xsl:with-param name="Id" select="'9cT'"/> 
	</xsl:call-template>  
  </tr>
  
  <tr style='mso-height-source:userset;height:18pt;'> 
    <td colspan="16" style='font-size:6.0pt;font-weight:bold;border-left:none;border-top:none;
    border-bottom:2.0pt solid;border-right:none'> 
      NO FURTHER MONIES OR OTHER BENEFITS MAY BE PAID OUT UNDER THESE PROGRAMS
      UNLESS THIS REPORT IS COMPLETED AND FILED AS REQUESTED BY EXISTING REGULATIONS (7 C.F.R. 210, 215, 
      AND 220)
    </td> 
  </tr>
  
  <tr style='mso-height-source:userset;height:7.5pt;'>
    <td colspan="10" style='font-size:6.0pt;border-right:none;border-top-width:3;border-bottom:none;border-left:none'> 
      FORM FNS-10 (10-90) Previous editions are obsolete
    </td>
    <td colspan="6" style='font-size:6.0pt;border-right:none;text-align:right;border-top-width:3;border-bottom:none;border-left:none'> 
      		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		</td>
  </tr>  	
  	
  <tr style='mso-height-source:userset;height:7.5pt;'>
   
    <td colspan="10" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
      NDB Electronic Version
    </td>
    
    <td colspan="6" style='font-size:6.0pt;text-align:right;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
      Page 1 of 2
    </td>
  </tr>  	 	
  
  
  <tr style='mso-height-source:userset;height:0.1pt;page-break-after:always;'> 
    <td colspan="16" style='border:none;'> 
       
    </td> 
  </tr>
  
  
  
  
  
  
  
  
  
  
  <tr style='mso-height-source:userset;height:8pt;'> 
    <td colspan="16" style='border:none;'> </td> 
  </tr>

  <tr style='mso-height-source:userset;height:18.9pt;'> 
    <td colspan="16" style='font-size:9.0pt;text-align:center;font-weight:bold;border-top:2.0pt solid;border-left:none;border-right:none;'> 
      PART B - (Complete Once A Year As Specified)
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:18.1pt;'> 
    <td colspan="3" style='font-size:7.0pt;font-weight:bold;border-left:none;border-bottom:none'> 
      
    </td> 
    
     <td style='font-size:7.0pt;text-align:center;font-weight:bold;border-bottom:none'> 
      FOR<br/>FNS
    </td>
  
    <td colspan="12" style='font-size:7.0pt;text-align:center;font-weight:bold;border-right:none;
    border-bottom:none;vertical-align:middle;'> 
      NUMBER OF MEALS SERVED
    </td>
        
  </tr>
 
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td style='font-size:7.0pt;font-weight:bold;border-left:none;border-top:none;border-right:none'> 
      
    </td> 
    
    <td colspan="2" style='font-size:7.0pt;text-align:center;font-weight:bold;border-left:none;border-top:none;'> 
      ITEM
    </td> 
    
     <td style='font-size:7.0pt;text-align:center;font-weight:bold;border-top:none;'> 
      USE<br/>ONLY
    </td>
  
    <td colspan="3" style='font-size:7.0pt;text-align:center;font-weight:bold;'> 
      PAID<br/>(A)
    </td>
 
    <td colspan="2" style='font-size:7.0pt;text-align:center;font-weight:bold;'> 
      FREE<br/>(B)
    </td>       
    
    <td colspan="2" style='font-size:7.0pt;text-align:center;font-weight:bold;'> 
      REDUCED PRICE<br/>(C)
    </td> 
   
    <td colspan="3" style='font-size:7.0pt;text-align:center;font-weight:bold;'> 
      TOTAL<br/>(D)
    </td>  
   
    <td colspan="2" style='font-size:7.0pt;text-align:center;border-right:none;font-weight:bold;'> 
      AVERAGE DAILY MEALS<br/>(E)
    </td>  
  </tr>
  
  <tr style='mso-height-source:userset;height:18.8pt;'> 
    <td style='font-size:7.0pt;font-weight:bold;border-left:none;border-bottom:none;'> </td> 
     <td colspan="2" style='font-size:7.0pt;font-weight:bold;border-bottom:none;'> 
      10. REPORT NO. OF MEALS SERVED<br/>&#160;&#160;&#160;&#160;&#160;IN PRIVATE SCHOOLS ONLY
    </td> 
    <td style='font-size:7.0pt;font-weight:bold;border-top:none;border-bottom:none;'> 
    </td>
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none;border-bottom:none'>   
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none;border-bottom:none;'> 
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none;border-bottom:none;'></td>  
    <td colspan="3" style='font-size:7.0pt;border-bottom:none'></td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none;border-bottom:none;'> 
    </td>  
  </tr>
 
 
 <tr style='mso-height-source:userset;height:30.0pt;'> 
    <td style='font-size:7.0pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none;'> </td> 
    <td colspan="2" style='font-size:7.0pt;border-top:none;'> 
      &#160;&#160;&#160;&#160;&#160;(Exclude private RCCI's but include<br/>
      &#160;&#160;&#160;&#160;&#160;in items 5 - 7.)<br/>a. National School Lunch Program
    </td> 
     <td style='font-size:7.0pt;font-weight:bold;border-top:none;'></td>
   <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='10a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
      vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='10a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>  
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
      vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='10a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="3" style='font-size:7.0pt;border-top:none;text-align:right;vertical-align:bottom;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='10a']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
      vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='10a']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
  </tr>



  <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td style='font-size:7.0pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none'> </td> 
    <td colspan="2" style='font-size:7.0pt;'> 
      b. NSLP - Meal Supplements
    </td> 
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'10b'"/> 
	</xsl:call-template>  
 </tr>
 
 
 
 <tr style='mso-height-source:userset;height:17.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'> </td> 
    <td colspan="2" style='font-size:7.0pt;'> 
      c. School Breakfast Program<br/>&#160;&#160;&#160;&#160;&#160;(Include Severe Need)
    </td> 
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'10c'"/> 
	</xsl:call-template>  
 </tr>



 <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'></td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;'> 
      d. Severe Need School Breakfast Program
    </td> 
     <xsl:call-template name="printOnlyFirst">
        	<xsl:with-param name="Id" select="'10d'"/> 
	</xsl:call-template>  
  </tr>
 
  
  
  <tr style='mso-height-source:userset;height:41.8pt;'> 
    <td style='font-size:7.0pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none'> 
    </td> 
    <td colspan="2" style='font-size:7.0pt;border-top:none;vertical-align:middle;'> 
      11. REPORT NO. OF MEALS SERVED<br/>&#160;&#160;&#160;&#160;&#160;
      IN RCCI'S ONLY<br/>&#160;&#160;&#160;&#160;&#160;(Include in Items 5 through 7)
      <br/>a. National School Lunch Program
    </td> 
     <td style='font-size:7.0pt;font-weight:bold;border-top:none;'> </td>
     <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='11a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
     <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='11a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='11a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="3" style='font-size:7.0pt;border-top:none;vertical-align:bottom;text-align:right;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='11a']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
     <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:bottom;border-right:none;border-top:none;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='11a']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
  
  
  <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td style='font-size:7.0pt;font-weight:bold;border-left:none;border-bottom:none;border-top:none'></td>   
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;'> 
      b. NSLP - Meal Supplements
    </td> 
    <td style='font-size:7.0pt;font-weight:bold;border-top:none;'> </td>
    <td colspan="12" style='background:silver;mso-pattern:auto none;'>      
    </td>
</tr>



  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'></td> 
    <td colspan="2" style='font-size:7.0pt;'> 
      c. School Breakfast Program<br/>&#160;&#160;&#160;&#160;&#160;(Include Severe Need)
    </td> 
     <xsl:call-template name="printOneRow">
        	<xsl:with-param name="Id" select="'11c'"/> 
	</xsl:call-template>  
  </tr>
  
  
  
  <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'></td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;'> 
      d. Severe Need School Breakfast Program
    </td> 
     <xsl:call-template name="printOnlyFirst">
        	<xsl:with-param name="Id" select="'11d'"/> 
	</xsl:call-template>  
  </tr>



<tr style='mso-rotate:90;height:45.8pt;'>
  	<td style="layout-flow:horizontal;mso-rotate:+90;font-size:8.0pt;font-weight:bold;border-left:none;
			border-top:none;border-bottom:none;text-align:right;">
    <span style="width:55.8pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		OCTOBER
	</span>	
    </td> 
    
    <td colspan="3" style='font-size:7.0pt;text-align:center;font-weight:bold;border-left:none;border-top:none;'> 
      <br/><br/>OPERATING A PROGRAM THIS MONTH
    </td> 
    
     <td colspan="3" style='font-size:7.0pt;text-align:center;font-weight:bold;border-top:none;'> 
      <br/>NATIONAL<br/>SCHOOL<br/>LUNCH<br/>(F)
    </td>
  
    <td colspan="2" style='font-size:7.0pt;text-align:center;font-weight:bold;'> 
      <br/>NATL SCH<br/>LUNCH<br/>Meal Suppl.<br/>(G)
    </td>
 
    <td colspan="2" style='font-size:7.0pt;text-align:center;font-weight:bold;'> 
      <br/>SCHOOL<br/>BREAKFAST<br/>(Inc. Sev. Nd)<br/>(H)
    </td>       
    
      
    <td colspan="2" style='font-size:7.0pt;text-align:center;font-weight:bold;'> 
      SCHOOL<br/>BREAKFAST<br/>(Sev. Nd Only)<br/>(I)
    </td>  
   
    <td colspan="2" style='font-size:7.0pt;text-align:center;border-right:none;font-weight:bold;'> 
      <br/><br/>COMMODITY<br/><br/>(J)
    </td>  
    
    <td style='font-size:7.0pt;text-align:center;border-right:none;font-weight:bold;'> 
      <br/><br/>SPECIAL<br/>MILK<br/>(K)
    </td> 
         
 </tr>
  
 
 <tr style='mso-height-source:userset;height:31.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'> 
    </td> 
    <td colspan="3" style='font-size:7.0pt;border-bottom:none;'> 
      12a. Number of Public Schools<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;(Exclude Residential Child Care Institutions in
      <br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;Columns F thru J, but include them in Column K.)
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>  
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12a']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12a']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
    <td style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12a']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
 
 
 <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'> 
    </td> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none'> 
      &#160;&#160;&#160;&#160;b. Membership (Enrollment)
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12b']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12b']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='12b']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
    <td style='font-size:7.0pt;border-right:none;background:silver;mso-pattern:auto none;'> 
    </td>  
  </tr>
 
  <tr style='mso-height-source:userset;height:31.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'> 
    </td> 
    <td colspan="3" style='font-size:7.0pt;border-bottom:none;'> 
      13a. Number of Private Schools<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;(Exclude Residential Child Care Institutions in 
      <br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;Columns F thru J, but include them in Column K.)
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>  
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13a']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13a']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
    <td style='color:blue;font-weight:bold;text-align:right; vertical-align:bottom;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13a']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
 
 
 <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'> 
    </td> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none'> 
      &#160;&#160;&#160;&#160;b. Membership (Enrollment)
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13b']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13b']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='13b']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
    <td style='font-size:7.0pt;border-right:none;background:silver;mso-pattern:auto none;'> 
	</td>  
  </tr>
 
 
 <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td rowspan="2" style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'></td> 
    <td colspan="3" style='font-size:7.0pt;border-bottom:none;'> 
      14a. Number of Residential Child Care Institutions
      
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
     <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14a']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>  
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14a']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14a']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14a']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
     <td rowspan="2" style='font-size:7.0pt;border-right:none;background:silver;mso-pattern:auto none;'> 
    </td>  
  </tr>
 
 
 <tr style='mso-height-source:userset;height:12.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none'> 
      &#160;&#160;&#160;&#160;b. Membership (Enrollment)
    </td> 
    
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    
  <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14b']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14b']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
   
    <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14b']/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td>  
   
   <td colspan="2" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='14b']/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
  </tr>


  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td rowspan="8" style='font-size:7.0pt;border-left:none;border-bottom:none;border-top:none'></td> 
    <td colspan="3" style='font-size:7.0pt;border-bottom:none;'> 
      15a. NUMBER OF CHILDREN APPROVED FOR<br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;a. Free lunches--public schools
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;border-right:none'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15a']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="9" rowspan="8" style='font-size:7.0pt;border-right:none;background:silver;mso-pattern:auto none;'></td>  
  </tr>
 
 
 <tr style='mso-height-source:userset;height:10.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none;border-bottom:none'> 
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;b. Free lunches--private schools
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;border-right:none'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15b']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
  
  <tr style='mso-height-source:userset;height:10.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none;border-bottom:none'> 
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;c. Free lunches--RCCI's
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='15c']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
  
  
  <tr style='mso-height-source:userset;height:10.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none;border-bottom:none'> 
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;d. Free lunches--TOTAL
    </td> 
     <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:if test="/Submissions/Time/ForCYMonth/@FiscalYear = 1995 or /Submissions/Time/ForCYMonth/@FiscalYear = 1996" >
    	<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15d']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
     </xsl:if>
     	<xsl:if test="/Submissions/Time/ForCYMonth/@FiscalYear = 1991 or /Submissions/Time/ForCYMonth/@FiscalYear = 1992 or /Submissions/Time/ForCYMonth/@FiscalYear = 1993 or /Submissions/Time/ForCYMonth/@FiscalYear = 1994" >
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15a']/Column[@ColumnOrder='1']/@Value + /Submissions/Submission/SubmissionData/Row[@RowNumber='15b']/Column[@ColumnOrder='1']/@Value + /Submissions/Submission/SubmissionData/Row[@RowNumber='15c']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</xsl:if>
    </td>  
  </tr>
  
  
  <tr style='mso-height-source:userset;height:10.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none;border-bottom:none'> 
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;e. Reduced-price lunches--public schools
    </td> 
     <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
	 <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='15e']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
 
  
  
  <tr style='mso-height-source:userset;height:10.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none;border-bottom:none'> 
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;f. Reduced-price lunches--private schools
    </td> 
     <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='15f']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
  
  
  <tr style='mso-height-source:userset;height:10.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none;border-bottom:none;'> 
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;g. Reduced-price lunches--RCCI's
    </td> 
    <td colspan="3" style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
     [@RowNumber='15g']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
  
  
  
  <tr style='mso-height-source:userset;height:10.8pt;'> 
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;border-top:none;border-right:none'> 
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;h. Reduced-price lunches--TOTAL
    </td> 
     <td colspan="3" style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;border-right:none'> 
	<xsl:if test="/Submissions/Time/ForCYMonth/@FiscalYear = 1995 or /Submissions/Time/ForCYMonth/@FiscalYear = 1996" >
    		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15h']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</xsl:if>
     	<xsl:if test="/Submissions/Time/ForCYMonth/@FiscalYear = 1991 or /Submissions/Time/ForCYMonth/@FiscalYear = 1992 or /Submissions/Time/ForCYMonth/@FiscalYear = 1993 or /Submissions/Time/ForCYMonth/@FiscalYear = 1994" >
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber='15e']/Column[@ColumnOrder='1']/@Value + /Submissions/Submission/SubmissionData/Row[@RowNumber='15f']/Column[@ColumnOrder='1']/@Value + /Submissions/Submission/SubmissionData/Row[@RowNumber='15g']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
	</xsl:if>
    </td>  
  </tr>
  
  
  
  <tr style='mso-height-source:userset;height:19.8pt;'> 
    <td style='border-left:none;border-bottom:none;border-top:none'></td> 
    <td colspan="3" style='font-size:7.0pt;font-weight:bold;'> 
      16.  NUMBER OF NONRESIDENTIAL CHILD<br/>&#160;&#160;&#160;&#160;&#160;CARE INSTITUTIONS
    </td> 
    <td colspan="11" style='border-top:none;background:silver;mso-pattern:auto none;'></td>
    <td style='color:blue;font-weight:bold;text-align:right;
     vertical-align:middle;border-right:none'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
      [@RowNumber='16']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
    </td>  
  </tr>
 
  <tr style='mso-height-source:userset;height:25.7pt;'>
  <td style="layout-flow:horizontal;mso-rotate:+90;font-size:7.0pt;font-weight:bold;border-left:none;
			text-align:center;">
    <span style="width:25.7pt;filter:progid:DXImageTransform.Microsoft.Matrix
		(DX='0',DY='0',M11='0',M12='1',M21='-1',M22='0',sizingmethod='auto expand');">
		JULY
		</span>
    </td> 
    <td colspan="3" style='font-size:6.0pt;font-weight:bold;'> 
      17.  NUMBER OF SUMMER CAMPS OPERATING<br/>&#160;&#160;&#160;&#160;&#160;
       A PROGRAM FOR THE MONTH OF JULY ONLY
    </td> 
    <td colspan="11" style='font-size:7.0pt;background:silver;mso-pattern:auto none;'></td>
	<td style='color:blue;font-weight:bold;text-align:right;vertical-align:middle;border-right:none'> 
		<xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row
			[@RowNumber='17']/Column[@ColumnOrder='6']/@Value,'#,##0','number')"/>
    </td>  
  </tr>

  <tr style='mso-height-source:userset;height:37.0pt;'> 
    <td colspan="16" style='font-size:7.0pt;border-right:none;border-left:none;'> 
      18. REMARKS<br/><xsl:value-of select="/Submissions/Submission/Remarks"/>
    </td> 
  </tr>

  <tr style='mso-height-source:userset;height:28.2pt;'> 
    <td colspan="11" style='font-size:7.0pt;border-left:none;'> 
      I CERTIFY THAT THIS REPORT IS TRUE AND CORRECT TO THE BEST OF MY
      KNOWLEDGE AND BELIEF.
    </td> 
    <td colspan="5" style='font-size:7.0pt;border-right:none;'> 
      19. AGENCY
    </td> 
   </tr>
   
  <tr style='mso-height-source:userset;height:31.1pt;'> 
    <td colspan="4" style='font-size:7.0pt;border-left:none;'> 
      20. SIGNATURE
    </td> 
    <td colspan="7" style='font-size:7.0pt;'> 
      21. TITLE
    </td> 
    <td colspan="5" style='font-size:7.0pt;border-right:none;'> 
      22. DATE SIGNED<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/StampDate"/>
    	</span>	
    </td> 
  </tr>
 
   <tr style='mso-height-source:userset;height:25.2pt;'>
   
    <td colspan="4" style='font-size:7.0pt;border-left:none;'> 
      STAMP DATE
			<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/StampDate"/>
    		</span>
    	 </td>
    
    <td colspan="7" style='font-size:7.0pt;border-right:none;'> 
      LAST UPDATED BY
			<br/><span style='text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    		</span>
    	 </td>
        
        
    <td colspan="5" style='font-size:7.0pt;border-right:none;'> 
      LAST UPDATED ON
			<br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    		<xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	</span>	
		</td>
   </tr>
  
 <tr style='mso-height-source:userset;height:8pt;'>
    <td colspan="10" style='font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
      FORM FNS-10 (10-90) Previous editions are obsolete
    </td>
    <td colspan="6" style='font-size:6.0pt;border-right:none;text-align:right;border-top:2.0pt solid;border-bottom:none;border-left:none'> 
      		Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
		</td>
  </tr>  	  	
 	
  <tr style='mso-height-source:userset;height:8pt;'>
   
    <td colspan="10" style='font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
      NDB Electronic Version
    </td>
    
    <td colspan="6" style='font-size:6.0pt;text-align:right;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
      Page 2 of 2
    </td>
  </tr>  	 	

   	
</table>		
</body>
</html>

</xsl:template>


<xsl:template name="printOneRow">
	<xsl:param name="Id"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;border-right:none;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
</xsl:template>


<xsl:template name="printBlackRow">
	<xsl:param name="Id"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;border-right:none;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
</xsl:template>

<xsl:template name="printOnlyFirst">
	<xsl:param name="Id"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;background:silver;mso-pattern:auto none;'> 
    </td>  
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;border-right:none;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
</xsl:template>


<xsl:template name="printBlackOnlyFirst">
	<xsl:param name="Id"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='background:silver;mso-pattern:auto none'> 
    </td>  
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;border-right:none;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='5']/@Value,'#,##0','number')"/>
    </td>  
</xsl:template>

<xsl:template name="printOnlySecond">
	<xsl:param name="Id"/>
	<xsl:param name="Flag"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='background:silver;mso-pattern:auto none'> 
    </td>  
    <td colspan="2">
		<xsl:choose>
		<xsl:when test="$Flag=0">
    		<xsl:attribute name="style">
			<xsl:value-of select="'font-size:7.0pt;vertical-align:middle;text-align:right;font-weight:bold;color:blue;'" />
			</xsl:attribute>
		</xsl:when>
		<xsl:otherwise>
    		<xsl:attribute name="style">
			<xsl:value-of select="'font-size:7.0pt;vertical-align:middle;text-align:right;'" />
			</xsl:attribute>
		</xsl:otherwise>
		 </xsl:choose>
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='background:silver;mso-pattern:auto none'> 
    </td>  
    <td colspan="3" style='background:silver;mso-pattern:auto none'> 
    </td>  
    <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'> 
    </td>  
</xsl:template>

<xsl:template name="printOnlyFourth">
	<xsl:param name="Id"/>
	<xsl:param name="Flag"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='background:silver;mso-pattern:auto none'> 
    </td>  
    <td colspan="2" style='background:silver;mso-pattern:auto none'> 
    </td>  
    <td colspan="2" style='background:silver;mso-pattern:auto none'> 
    </td>  
    <td colspan="3">
		<xsl:choose>
		<xsl:when test="$Flag=0">
    		<xsl:attribute name="style">
			<xsl:value-of select="'font-size:7.0pt;vertical-align:middle;text-align:right;font-weight:bold;color:blue;'" />
			</xsl:attribute>
		</xsl:when>
		<xsl:otherwise>
    		<xsl:attribute name="style">
			<xsl:value-of select="'font-size:7.0pt;vertical-align:middle;text-align:right;'" />
			</xsl:attribute>
		</xsl:otherwise>
		 </xsl:choose>
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'> 
    </td>  
</xsl:template>


<xsl:template name="printTwoEmpty">
	<xsl:param name="Id"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;font-weight:bold;color:blue;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='background:silver;mso-pattern:auto none;'>
    </td>  
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>
    </td>  
</xsl:template>


<xsl:template name="printBlackTwoEmpty">
	<xsl:param name="Id"/>
    <td style='font-size:7.0pt;'> 
      
    </td>
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>  
    <td colspan="2" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='background:silver;mso-pattern:auto none;'>
    </td>  
    <td colspan="3" style='font-size:7.0pt;vertical-align:middle;text-align:right;'> 
         <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$Id ]/Column[@ColumnOrder='4']/@Value,'#,##0','number')"/>
    </td> 
    <td colspan="2" style='background:silver;mso-pattern:auto none;border-right:none;'>
    </td>  
</xsl:template>


</xsl:stylesheet>