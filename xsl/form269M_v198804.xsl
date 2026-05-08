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
	mso-header-margin:.5in;
	mso-footer-margin:.25in;
	mso-page-orientation:portrait;
	mso-horizontal-page-align:center;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:528pt}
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
	mso-number-format:"\#\,\#\#0";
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
<col style="mso-width-source:userset;width:55pt"/>
<col style="mso-width-source:userset;width:95pt"/>
<col style="mso-width-source:userset;width:44pt"/>
<col style="mso-width-source:userset;width:82pt"/>
<col style="mso-width-source:userset;width:60pt"/>
<col style="mso-width-source:userset;width:20pt"/>
<col style="mso-width-source:userset;width:50pt"/>
<col style="mso-width-source:userset;width:39pt"/>
<col style="mso-width-source:userset;width:19pt"/>
<col style="mso-width-source:userset;width:29pt"/>
<col style="mso-width-source:userset;width:35pt"/>  

  <tr style='mso-height-source:userset;height:15.1pt;'> 
    <td colspan="11" style='border-top: 2pt solid;font-size:10pt;font-weight:bold;border-left:none;border-right:none;border-bottom:none;'> 
      <div align="center">FINANCIAL STATUS REPORT</div>
    </td>
  </tr>
  
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="11" style='vertical-align:top;text-align:center;border-top:none;border-left:none;border-right:none;
    border-bottom:none'> 
      <xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/> -- 
      <span style='font-style:italic'>(Long Form)</span>
    </td>
  </tr>
    
   <tr style='mso-height-source:userset;height:30.1pt;'> 
    <td colspan="3" style='border-top: 1.2pt solid;vertical-align:top;text-align:left;border-bottom:none;'><div align="left">1. Federal Agency and Organizational Element<br/>&#160;&#160;&#160;&#160;to Which Report is Submitted</div>
    </td>
    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:top;text-align:left;border-bottom:none;border-left:none;'><div align="left">2. Federal Grant or Other Identifying Number Assigned<br/>&#160;&#160;&#160;&#160;By Federal Agency</div>  
    </td>
    <td colspan="4" style='border-top: 1.2pt solid;vertical-align:top;text-align:left;border-bottom:none;border-left:none;'><div align="center"></div>
    </td>
   </tr> 
     
<tr style='mso-height-source:userset;height:21.1pt;'> 
    <td colspan="3" style='font-size:8.0pt;font-weight:bold;border-top:none;vertical-align:top;'>
    <xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@CalendarYear) >0">
    &#160;&#160;&#160;&#160;FOOD AND NUTRITION SERVICE, USDA
    </xsl:if>
    </td>
    <td colspan="4" style='border-top:none;'> 
    </td>
    <td colspan="4" style='font-size:8.0pt;font-weight:bold;border-top:none;
    vetical-align:top;text-align:center'> 
    </td>
</tr> 

<tr style='mso-height-source:userset;height:12.0pt;'>
		<td colspan="11" style='border-bottom:none'> 
		<div align="left">3. Recipient Organization (Name and complete address, including ZIP code)</div>
		</td>
</tr>  
<tr style='mso-height-source:userset;height:35.7pt;'>
   <td colspan="11" style='border-top:none;font-weight:bold'>
		<xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@CalendarYear) > 0">
    &#160;&#160;&#160;&#160;&#160;
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/> 
	<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
    <br/>
    &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/> <br/>
    &#160;&#160;&#160;&#160;
    <xsl:if test="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City !=''"><xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/>, 
    </xsl:if>
    <xsl:if test="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City !=''">
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>, </xsl:if>
    <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>	</xsl:if>
   </td>
  </tr>  

<tr style='mso-height-source:userset;height:14.3pt;'> 
    <td colspan="2" style='border-bottom:none;'> 
      <div align="left">4. Employer Identification Number</div>
    </td>
    <td colspan="3" style='border-bottom:none;'> 
      <div align="left">5. Recipient Account Number or Identifying Number</div>
    </td>
    <td colspan="2" style='border-bottom:none;'> 
      <div align="left">6. Final Report</div>
    </td>
    <td colspan="4" style='border-bottom:none;'> 
      <div align="left">7. Basis</div>
    </td>
 </tr> 

 <tr style='mso-height-source:userset;height:15.0 pt;'> 
    <td colspan="2" style='border-top:none;'> 
    </td>
  <td colspan="3" style='border-top:none;vertical-align:center;font-weight:bold'> 
      &#160;&#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
  </td>
  <td colspan="2" style='border-top:none;text-align:left;'>
   <xsl:if test= "string-length(/Submissions/Submission/Time[@Level]/ForCYMonth/@FiscalYear) &gt; 0">
    <xsl:if test="/Submissions/Submission/IsFinal=1"> <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>YES &#160;&#160;___ NO
	</xsl:if>
    <xsl:if test="/Submissions/Submission/IsFinal=0">___ YES &#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>NO
	</xsl:if>
	</xsl:if>
	<xsl:if test= "string-length(/Submissions/Submission/Time[@Level]/ForCYMonth/@FiscalYear) = 0">
	&#160;___ YES &#160;___ NO	
	</xsl:if>
     
    </td>
    
    <td colspan="4" style='border-top:none;'>
    &#160;&#160;&#160;__ Cash &#160;&#160;__ Accrual
    </td>
    
     </tr> 
  	
  	
  <tr style='mso-height-source:userset;height:14.1pt;'> 
      
     <td colspan="4" style='border-bottom:none;border-right:none;'> 
      <div align="left">8. Funding/Grant Period</div>
     </td>
           
    <td colspan="7" style='border-bottom:none;'> 
      <div align="left">9. Period Covered by this report</div>
     </td>
   </tr> 
   
   <tr style='mso-height-source:userset;height:14.1pt;'> 
      
     <td colspan="4" style='border-bottom:none;border-top:none;border-right:none;'>
     <xsl:if test="string-length(/Submissions/Submission/Time/ForCYMonth/@CalendarYear) > 0">
		&#160;&#160;&#160;GY <b><xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/></b>
	 </xsl:if>
    </td>
           
    <td colspan="7" style='border-bottom:none;border-top:none;border-right:none;'>
    &#160;&#160;&#160;
    <xsl:if test= "string-length(/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalQuarter) = 0">
    Quarter 
   <b>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalQuarter"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalQuarter"/>
     </b>, 
 </xsl:if>
  <xsl:if test= "string-length(/Submissions/Submission/Time[@Level]/ForCYMonth/@FiscalYear) &gt; 0">
   GY 
   <b>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Year']/ForCYMonth/@FiscalYear"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Quarter']/ForCYMonth/@FiscalYear"/>
	 <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>
     </b>,
 </xsl:if>
  <xsl:if test= "string-length(/Submissions/Submission/Time[@Level]/ForCYMonth/@FiscalYear) &gt; 0">
     Revision </xsl:if><b><xsl:value-of select="/Submissions/Submission/Revision"/></b>
    </td>
  </tr>
   
 
   
  	
  	
  <tr style='mso-height-source:userset;height:15.3pt;'> 
      
    <td colspan="4" style='border-bottom:none;'> 
      <div align="left">10. Transactions:</div>
    </td>
    
    <td colspan="2" style='border-bottom:none;'> 
      <div align="center">I</div>
       
    </td>
    
    <td colspan="2" style='border-bottom:none;'> 
      <div align="center">II</div>
    </td>
    
    <td colspan="3" style='border-bottom:none;'> 
      <div align="center">III</div>
    </td>
    
     </tr> 	
     
     <tr style='mso-height-source:userset;height:15.3pt;'> 
      
    <td colspan="4" style='border-top:none;'> 
      <div align="left"></div>
    </td>
    
    <td colspan="2" style='border-top:none;vertical-align:top'> 
      <div align="center">Previously Reported</div>
       
    </td>
    
    <td colspan="2" style='border-top:none;vertical-align:top'> 
      <div align="center">This Period</div>
    </td>
    
    <td colspan="3" style='border-top:none;vertical-align:top'> 
      <div align="center">Cumulative</div>
    </td>
    
     </tr> 	
  	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;vertical-align:middle;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;a.&#160;&#160;&#160;
      Total outlays</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='1']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    
    </td>
    
     </tr> 	
  	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;b.&#160;&#160;&#160;
      Refunds, rebates, etc.</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    
       
    </td>
    
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
    
     </tr> 	
  	
  	<tr style='mso-height-source:userset;height:23.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;c.&#160;&#160;&#160;
      Program income used in accordance with the deduction
      <br/>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;alternative</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
           
    </td>
    
    <td colspan="2" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
     
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     
    </td>
    
     </tr> 	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;d.&#160;&#160;&#160;
      Net outlays (Line a, less the sum of lines b and c)</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
       
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
       
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='4']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
       
    </td>
    
     </tr> 	
  	
  <tr style='mso-height-source:userset;height:3.6pt;'> 
      
    <td colspan="11" style='backgroup-color:black;background:silver;mso-pattern:auto none;'> 
      <div align="left"> </div>
    </td>
    
  </tr> 		
  
  
  <tr style='mso-height-source:userset;height:11.3pt;'> 
      
    <td colspan="4" style='font-weight:bold;border-bottom:none;'> 
      <div align="left">Recipient's share of net outlays, consisting of:</div>
    </td>
    
     <td colspan="2" style='border-bottom:none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='border-bottom:none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='border-bottom:none;'> 
      <div align="center"> </div>
    </td>
    
   
   </tr> 		
  	
  <tr style='mso-height-source:userset;height:12.3pt;'> 
      
    <td colspan="4" style='border-top:none;vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;e.&#160;&#160;&#160;
      Third party (in-kind) contributions</div>
    </td>
    
    <td colspan="2" style='border-top:none;text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
     
       
    </td>
    
    <td colspan="2" style='border-top:none;text-align:right;vertical-align:middle;font-weight:bold;color:blue'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
     
    </td>
    
    <td colspan="3" style='border-top:none;text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='5']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     
    </td>
    
     </tr> 	
  	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;f.&#160;&#160;&#160;&#160;
      Other Federal awards authorized to be used to mach this award</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='6']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
    </td>
    
    <td colspan="2" style='
    text-align:right;vertical-align:middle;font-weight:bold;color:blue'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='6']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
  
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='6']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
    
     </tr> 	
  	
  	
  	<tr style='mso-height-source:userset;height:23.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;g.&#160;&#160;&#160;
      Program income used in accordance with the matching or cost<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
      sharing alternative</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='7']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
     </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;font-weight:bold;color:blue'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='7']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
     
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='7']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     
    </td>
    
     </tr> 	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;h.&#160;&#160;&#160;
      All other recipient outlays not shown on lines e, f or g</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='8']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
     
       
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;font-weight:bold;color:blue'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='8']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
     
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='8']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     
    </td>
    
     </tr> 	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;i.&#160;&#160;&#160;&#160;
      Total recipient share of net outlays (Sum of lines e, f, g and h)</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='9']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
       
   </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='9']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
       
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='9']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    
    </td>
    
     </tr> 	
  	
  <tr style='mso-height-source:userset;height:3.6pt;'> 
      
    <td colspan="11" style='backgroup-color:black;background:silver;mso-pattern:auto none;'> 
      <div align="left"> </div>
    </td>
    
  </tr> 			
  	
  	
<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;j.&#160;&#160;&#160;&#160;
      Federal share of net outlays (line d less line i)</div>
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
     
    </td>
    
    <td colspan="2" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='10']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    
    </td>
    
     </tr> 	
  	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;k.&#160;&#160;&#160;
      Total unliquidated obligations</div>
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='11']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
   
    </td>
    
     </tr> 	
  	
  	
<tr style='mso-height-source:userset;height:20.0pt;'> 
   <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;l.&#160;&#160;&#160;&#160;
      Recipient's share of unliquidated obligations</div>
    </td>
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    <td colspan="3" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='12']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr> 	
  	
 <tr style='mso-height-source:userset;height:20.0pt;'> 
     <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;m.&#160;&#160;&#160;
      Federal share of unliquidated obligations</div>
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='13']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
   
    </td>
  </tr> 	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;n.&#160;&#160;&#160;
      Total federal share (sum of lines j and m)</div>
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='14']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    
    </td>
    
     </tr> 	
  
  <tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;o.&#160;&#160;&#160;
      Total federal funds authorized for this funding period</div>
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
            
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      
    </td>
    
    <td colspan="3" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='15']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
    
     </tr> 	
  
  
  <tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;p.&#160;&#160;&#160;
      Unobligated balance of federal funds (Line o minus line n)</div>
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='text-align:right;vertical-align:middle;'> 
      <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='16']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
    
     </tr> 	
  
  <tr style='mso-height-source:userset;height:3.6pt;'> 
      
    <td colspan="11" style='backgroup-color:black;background:silver;mso-pattern:auto none;'> 
      <div align="left"> </div>
    </td>
    
  </tr> 			  	
    	
   <tr style='mso-height-source:userset;height:11.3pt;'> 
      
    <td colspan="4" style='font-weight:bold;border-bottom:none;'> 
      <div align="left">Program income, consisting of</div>
    </td>
    
    <td colspan="2" style='border-bottom:none;background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='border-bottom:none;background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='border-bottom:none;'> 
      <div align="center"> </div>
    </td>
    
     </tr> 	
  	
  	
  	 <tr style='mso-height-source:userset;height:12.3pt;'> 
      
    <td colspan="4" style='border-top:none;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;q.&#160;&#160;&#160;
      Disbursed program income shown on lines c and/or g above</div>
    </td>
    
    <td colspan="2" style='border-top:none;
    background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='border-top:none;
    background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='border-top:none;
    text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='17']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
    </td>
  </tr> 	
  	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;
    '> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;r.&#160;&#160;&#160;&#160;
      Disbursed program income using the addition alternative</div>
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='18']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
   
    </td>
    
     </tr> 	
  	
  	
  	<tr style='mso-height-source:userset;height:20.0pt;'> 
      
    <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;s.&#160;&#160;&#160;
      Undisbursed program income</div>
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
       
    </td>
    
    <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
    </td>
    
    <td colspan="3" style='text-align:right;font-weight:bold;color:blue;vertical-align:middle;'> 
     <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='19']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
   
    </td>
    
     </tr> 	
  	
<tr style='mso-height-source:userset;height:20.0pt;'> 
  <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;t.&#160;&#160;&#160;&#160;
      Total program income realized (Sum of lines q, r and s)</div>
  </td>  
  <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
  </td>
  <td colspan="2" style='background:silver;mso-pattern:auto none;'> 
      <div align="center"> </div>
  </td>
  <td colspan="3" style='text-align:right;vertical-align:middle;'> 
    <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='20']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
  </td>
</tr> 	

<tr style='mso-height-source:userset;height:20.0pt;'> 
  <td colspan="3" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;u.&#160;&#160;&#160;&#160;
      Admin Costs Net Outlays</div>
  </td> 
   <td colspan="1" style='vertical-align:middle;'> 
      <div align="right">
 <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='21']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     </div>
  </td> 
  <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;w.&#160;&#160;&#160;
      Admin Costs Fed Shr Outlays</div>
  </td>
  <td colspan="3" style='vertical-align:middle;'> 
      <div align="right">
 <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='23']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     </div>
  </td>
 </tr>  
 
 <tr style='mso-height-source:userset;height:20.0pt;'> 
  <td colspan="3" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;v.&#160;&#160;&#160;&#160;
      Admin Costs Total Unl Obl</div>
  </td> 
   <td colspan="1" style='vertical-align:middle;'> 
      <div align="right">
 <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='22']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     </div>
  </td> 
  <td colspan="4" style='vertical-align:middle;'> 
      <div align="left">&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;x.&#160;&#160;&#160;&#160;
      Admin Costs Fed Shr Unl Obl</div>
  </td>
  <td colspan="3" style='vertical-align:middle;'> 
      <div align="right">
 <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowOrder='24']/Column[@ColumnOrder='3']/@Value,'#,##0','number')"/>
     </div>
  </td>
 </tr>  
 
 <tr style='mso-height-source:userset;height:23.0pt;'> 
      
    <td colspan="1" style='border-bottom:none;'> 
      <div align="left"> <br/>11.&#160;Indirect</div>
    </td>
    
    <td colspan="4" style='
    border-right:none'> 
      <div align="left">a. Type of Rate (Place "X" in appropriate box)<br/>&#160;&#160;&#160;&#160;
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;___&#160;&#160;
      Provisional&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;___&#160;&#160;
      Predetermined</div>
     </td>
   <td colspan="2" style='
    border-left:none;border-right:none;'> 
      <div align="left"> <br/>___&#160;&#160;Final</div>
    </td>
  <td colspan="4" style='
    border-left:none;'> 
      <div align="center"> <br/>___&#160;&#160;Fixed</div>
    </td>
  </tr> 
 
 
 <tr style='mso-height-source:userset;height:16.0pt;'> 
      
    <td colspan="1" style='border-top:none;'> 
      <div align="center">&#160;&#160;&#160;Expense</div>
    </td>
    <td colspan="1" style=''> 
      <div align="left">b. Rate</div>
    </td>
    <td colspan="2" style=''> 
      <div align="left">c. Base</div>
    </td>
    <td colspan="3" style=''> 
      <div align="left">d. Total Amount</div>
    </td>
    <td colspan="4" style=''> 
      <div align="left">e. Federal Share</div>
    </td>
</tr> 
 
 
 <tr style='mso-height-source:userset;height:35.1pt;'> 
      
    <td colspan="11" style='border-top:none;'> 
      <div align="left">12. Remarks: <i>Attach any explanations deemed necessary or information required by Federal sponsoring 
      agency in compliance with governing<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;legislation.</i></div>
    </td>
    
 </tr> 
 
 <tr style='mso-height-source:userset;height:24.0pt;'> 
      
    <td colspan="11" style='border-top:none;'> 
      <div align="left">13. Certification: <b>I certify to the best of my knowledge and belief that this report is correct 
      and complete and that all outlays and<br/>
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;
      &#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;unliquidated obligations are for the purposes set forth in the award documents.</b></div>
    </td>
    
 </tr> 
 
   	
  	<tr style='mso-height-source:userset;height:23pt;'>
   
    <td colspan="5" style=''> 
      <div align="left">Name and Title</div>
    </td>
    
    <td colspan="6" style=''> 
      <div align="left">Telephone (Area code, number and extension)</div>
    </td>
    
    </tr>  	
    
    
    <tr style='mso-height-source:userset;height:23pt;'>
   
    <td colspan="5" style=''> 
      <div align="left">Signature of Authorized Certifying Official</div>
    </td>
    
    <td colspan="6" style=''> 
      <div align="left">Date Report Submitted</div>
    </td>
    
    </tr>  	
       
    <tr style='mso-height-source:userset;height:23.2pt;'> 
    <td colspan="3" style='border-bottom: 2pt solid;'>STAMP DATE
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/StampDate"/>
    	 </span>
    </td>
    <td colspan="3" style='border-bottom: 2pt solid;'>LAST UPDATED BY
    	<br/><span style='text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
    	 </span>
    </td>
    <td colspan="5" style='border-bottom: 2pt solid;'>LAST UPDATED ON
    	<br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
    	 <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
    	 </span>
    </td>
  </tr>
    
   	<tr style='mso-height-source:userset;height:12pt;'>
    <td colspan="3" style='font-size:7.0pt;border-right:none;border-bottom:none;border-left:none'> 
      <div align="left">Standard Form 269 (REV 4-88) Previous editions not usable</div>
    </td>
    <td colspan="3" style='font-size:7.0pt;border-right:none;border-bottom:none;border-left:none'> 
      <div align="center">Prescribed by OMB Circulars A-102 and A-110</div>
    </td>
   <td colspan="5" style='font-size:7.0pt;border-right:none;border-bottom:none;border-left:none;text-align:right'> 
    Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
     </td>
	</tr>  	
  	
    <tr style='mso-height-source:userset;height:10.5pt;'>
    <td colspan="6" style='font-size:7.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
      <div align="left">NDB Electronic Version</div>
    </td>
    <td colspan="5" style='font-size:7.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'> 
      <div align="right">Page 1 of 1</div>
    </td>
    </tr>  	 	
    
            
   	
</table>		
</body>
</html>

</xsl:template>

</xsl:stylesheet>