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
  
<xsl:variable name="HtmlPage1Rows">14</xsl:variable>
<!--<xsl:variable name="HtmlPage2Rows">31</xsl:variable>-->
<xsl:variable name="HtmlPage1HeaderRows">19</xsl:variable>
<!--<xsl:variable name="HtmlPage2HeaderRows">8</xsl:variable>-->
<xsl:variable name="totalRow">
	<xsl:value-of select="count(Submissions/Submission/SubmissionData/Row)" />
</xsl:variable>
<xsl:variable name="totalPage">
	<xsl:choose>
	<xsl:when test="$totalRow &gt; $HtmlPage1Rows">
		<!--<xsl:value-of select="ceiling(($totalRow - $HtmlPage1Rows) div $HtmlPage2Rows) +1" />-->
	</xsl:when>	
	<xsl:otherwise>
		<xsl:value-of select="1" />
	</xsl:otherwise>
	</xsl:choose>
</xsl:variable>

<xsl:variable name="col1Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=1]/@Value)" />
</xsl:variable>
<xsl:variable name="col2Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=2]/@Value)" />
</xsl:variable>
<xsl:variable name="col3Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=3]/@Value)" />
</xsl:variable>
<xsl:variable name="col4Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=4]/@Value)" />
</xsl:variable>
<xsl:variable name="col5Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=5]/@Value)" />
</xsl:variable>
<xsl:variable name="col6Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=6]/@Value)" />
</xsl:variable>
<xsl:variable name="col7Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=7]/@Value)" />
</xsl:variable>
<xsl:variable name="col8Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=8]/@Value)" />
</xsl:variable>
<xsl:variable name="col9Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=9]/@Value)" />
</xsl:variable>
<xsl:variable name="col10Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=10]/@Value)" />
</xsl:variable>
<xsl:variable name="col11Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=11]/@Value)" />
</xsl:variable>
<xsl:variable name="col12Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=12]/@Value)" />
</xsl:variable>
<xsl:variable name="col13Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=13]/@Value)" />
</xsl:variable>
<xsl:variable name="col14Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=14]/@Value)" />
</xsl:variable>
<xsl:variable name="col15Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=15]/@Value)" />
</xsl:variable>
<xsl:variable name="col16Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=16]/@Value)" />
</xsl:variable>
<xsl:variable name="col17Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=17]/@Value)" />
</xsl:variable>
<xsl:variable name="col18Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=18]/@Value)" />
</xsl:variable>
<xsl:variable name="col19Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=19]/@Value)" />
</xsl:variable>
<xsl:variable name="col20Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=20]/@Value)" />
</xsl:variable>
<xsl:variable name="col21Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=21]/@Value)" />
</xsl:variable>
<xsl:variable name="col22Sum">
      <xsl:value-of select="sum(Submissions/Submission/SubmissionData/Row[@RowNumber=1]/Column[@ColumnOrder=22]/@Value)" />
</xsl:variable>


<xsl:template name="ExcelPageBreaks">
	<xsl:param name="currPageNumber" />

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
	<xsl:choose>
	<xsl:when test="$currPageNumber = 1">
		<xsl:value-of select="$HtmlPage1Rows + $HtmlPage1HeaderRows" />
	</xsl:when>	
	<xsl:otherwise>
		<!--<xsl:value-of select="($HtmlPage2Rows + $HtmlPage2HeaderRows) * ($currPageNumber - 1) + $HtmlPage1Rows + $HtmlPage1HeaderRows" />-->
	</xsl:otherwise>
	</xsl:choose>
	<xsl:text disable-output-escaping="yes">
	    &lt;/x:Row>
	    &lt;/x:RowBreak>
	</xsl:text>
	<xsl:if test="$currPageNumber = $totalPage - 1 ">
		<xsl:text disable-output-escaping="yes">
	    &lt;/x:RowBreaks>
	&lt;/x:PageBreaks>
	</xsl:text>
	</xsl:if>
	<xsl:if test="$currPageNumber &lt; $totalPage - 1">
		<xsl:call-template name="ExcelPageBreaks">
			<xsl:with-param name="currPageNumber" select="$currPageNumber + 1" />
		</xsl:call-template>
	</xsl:if>
</xsl:template>


<xsl:template match='/'>

<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head>
	<meta http-equiv="Content-Type" content="text/html; charset=UTF-8"/>
	<meta name="ProgId" content="Excel.Sheet"/>
	<xsl:text disable-output-escaping="yes">
&lt;style>
&lt;!--
@page
	{mso-header-data:&amp;RPage &amp;P of &amp;N;
	margin:0.1in 0.1in 0.1in 0.1in;
	mso-horizontal-page-align:center;
	mso-header-margin:1.0in;
	mso-footer-margin:0in;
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
	height:16pt}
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
	mso-number-format:General;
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
        &lt;x:Scale>95&lt;/x:Scale>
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
        &lt;x:Scale>95&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
     						<!--</xsl:text>
						<xsl:call-template name="ExcelPageBreaks">
							<xsl:with-param name="currPageNumber" select="1" />
						</xsl:call-template>
						<xsl:text disable-output-escaping="yes">-->
       &lt;x:PageBreaks>
     &lt;x:RowBreaks>
      
      &lt;x:RowBreak>
       &lt;x:Row>47&lt;/x:Row>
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
  <!--<table cellspacing="0">
    <col style="mso-width-source:userset;width:106pt"/>
    <col style="mso-width-source:userset;width:53pt"/>
    <col style="mso-width-source:userset;width:116pt"/>
    <col style="mso-width-source:userset;width:37pt"/>
    <col style="mso-width-source:userset;width:47pt"/>
    <col style="mso-width-source:userset;width:94pt"/>
    <col style="mso-width-source:userset;width:47pt"/>
    <col style="mso-width-source:userset;width:47pt"/>
    <col style="mso-width-source:userset;width:94pt"/>
		<xsl:call-template name="Header" />
	  <xsl:call-template name="columnHeader" />	
  </table>-->
  <table cellspacing="0">
    <col style="mso-width-source:userset;width:70pt"/>
    <col style="mso-width-source:userset;width:46pt"/>
    <col style="mso-width-source:userset;width:128pt"/>
    <col style="mso-width-source:userset;width:49pt"/>
    <col style="mso-width-source:userset;width:32pt"/>
    <col style="mso-width-source:userset;width:62pt"/>
    <col style="mso-width-source:userset;width:29pt"/>
    <col style="mso-width-source:userset;width:6pt"/>
    <col style="mso-width-source:userset;width:62pt"/>
    <col style="mso-width-source:userset;width:34pt"/>
    <xsl:call-template name="Header" />
    <xsl:call-template name="columnHeader" />
  </table>

</body>
</html>

</xsl:template>




  
<xsl:template name="Header">
   <tr style='mso-height-source:userset;height:18pt;font-weight:bold;'> 
    <td colspan="10" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'> 
      <div align="right"><br/>
      </div>
    </td>
  </tr>
 
  <tr style='mso-height-source:userset;height:23.25pt;'> 
    <td  colspan="10" style='border-left:none;border-right:none;border-bottom:none;border-top: 2pt solid;vertical-align:bottom;'> 
      <div align="center" >U.S. DEPARTMENT OF AGRICULTURE - FOOD AND NUTRITION SERVICE</div>
    </td>
  </tr>
 
  <tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'> 
    <td colspan="10" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'> 
      <div align="center">PARTICIPATION IN FOOD PROGRAMS - BY RACE</div>
    </td>
  </tr>

  <!--<tr style='mso-height-source:userset;height:15.0pt;font-weight:bold;'>
    <td colspan="10" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      
    </td>
  </tr>-->
 
  <tr style='mso-height-source:userset;height:23.25pt;'> 
    <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom: 1.2pt solid;;vertical-align:bottom;'> 
      <div align="center" valign="bottom">FNS Instruction 113-1</div>
    </td>
  </tr>
  
 
  
  <tr style='mso-height-source:userset;height:12.0pt;'> 
    <td colspan="2" style='border-left:none;border-bottom:none'>1. STATE/ITO:</td>
    <td colspan="1" style='border-bottom:none'> 2. PROGRAM: ("X" one only)</td>
    <td colspan="4" style='border-bottom:none'>3A. NAME OF PROJECT AREA: </td>
    <td colspan="3" style='border-bottom:none;border-right:none;'>3B. PROJECT AREA CODE: </td>    
  </tr>
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="2" rowspan = "2" style='border-left:none;border-top:none;text-align:left;vertical-align:middle;font-weight:bold;'>

      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
      <xsl:value-of select="/Submissions/Submission/DistributionAgency/@DistributionAgencyId"/>
    </td>
    <td colspan ="1" style='border-top:none;border-bottom:none'>
      
      <span style='font-weight:bold;'>
        &#160;&#160;&#160;&#160;__</span>&#160;&#160;SNAP            
      
      
      
    </td>
    <td colspan="4"  style='border-top:none;border-bottom:none;vertical-align:middle;font-weight:bold;'>
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
    </td>
    <td colspan="3" style='border-top:none;border-bottom:none;border-right:none;vertical-align:middle;font-weight:bold;'>
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
      
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:16.0pt;'>
    
    <td colspan="1" style='border-top:none;'>
      <span style='font-weight:bold;'>
        &#160;&#160;&#160;&#160;<u> X </u>
      </span>&#160;&#160;FDPIR
      
    </td>
    <td colspan="4" style='border-top:none;'></td>
    <td colspan="3" style='border-top:none;border-right:none;'></td>
  </tr>
 
  
  <tr style='mso-height-source:userset;height:12.0pt;'>
    <td colspan="4" style='border-top:none;border-left:none;border-bottom:none'>
      4. NAME &amp; ADDRESS OF REPORTING AGENCY: 
      
    </td>
    <td colspan="6"  style='border-top:none;border-right:none;border-bottom:none'>
      5. REPORTING YEAR:
      
    </td>
  </tr>

  <tr style='mso-height-source:userset;height:50.0pt;'>
    <td colspan="4" style='border-top:none;border-left:none;border-bottom: 0.5pt solid #000000;' >
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/><br/>
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
      <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/><br/>
      </xsl:if>
      <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
      </xsl:if>
      &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/> &#160;
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/> - 
      <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip"/>
      <!--<xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
        , <xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip,1,7)"/>
      </xsl:if>-->

    </td>
    <td colspan="6"  style='border-top:none;border-right:none;border-bottom: 0.5pt solid #000000;'>
      &#160;&#160;&#160;&#160;July&#160;
      <span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/Time/ForCYMonth/@FiscalYear"/>
      </span>, Revision&#160;<span style='font-weight:bold;'>
        <xsl:value-of select="/Submissions/Submission/Revision"/>
      </span>
    </td>
    
  </tr>
  
  
</xsl:template>

  <xsl:template name="columnHeader">
    <tr style='mso-height-source:userset;height:8.49pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:11.0pt;'>
      <td colspan="5" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
      <td style='vertical-align:middle;font-size:7.0pt;border-left: 0.5pt solid #000000;border-right: 0.5pt solid #000000;border-bottom: none;border-top: 0.5pt solid #000000;'>
        <u>COLUMN A</u>
      </td>
      <td colspan="2" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>

      </td>

      <td colspan="1" style='vertical-align:middle;font-size:7.0pt;border-left: 0.5pt solid #000000;border-right: 0.5pt solid #000000;border-bottom: none;border-top: 0.5pt solid #000000;'>
        <u>COLUMN B</u>
      </td>
      <td style='border-left:none;border-right:none;border-top:none;border-bottom:none;'></td>
    </tr>
    <tr style='mso-height-source:userset;height:95.75pt;'>
      <td colspan="5" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
        
      </td>
           
      <td style='vertical-align:bottom;font-size:7.0pt;border-left: 0.5pt solid #000000;border-right: 0.5pt solid #000000;border-bottom: 0.5pt solid #000000;border-top: none;'>
        <br/> <!--<u>COLUMN A</u>--> <br/><br/><br/><br/> TOTAL <br/>NUMBER OF <br/>HOUSEHOLD <br/>CONTACTS <br/>BY RACE
      </td>
      <td colspan="2" style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
        
      </td>
      
      <td colspan="1" style='vertical-align:bottom;font-size:7.0pt;border-left: 0.5pt solid #000000;border-right: 0.5pt solid #000000;border-bottom: 0.5pt solid #000000;border-top: none;'>
        <br/><!--<u>COLUMN B</u>--><br/>
          NUMBER OF <br/>HISPANIC <br/>OR LATINO <br/>HOUSEHOLD <br/>CONTACTS <br/>
          REPORTED <br/>IN COLUMN A <br/>BY RACE
        
      </td>
      <td style='border-left:none;border-right:none;border-top:none;border-bottom:none;'>
        
      </td>
      
    </tr>

    <tr style='mso-height-source:userset;height:8.49pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
          HOUSEHOLD        
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        6. AMERICAN INDIAN OR ALASKA NATIVE
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'6'"/>
      </xsl:call-template>
    </tr>
    
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        CONTACTS
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        7. ASIAN
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'7'"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        WHO
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        8. BLACK OR AFRICAN AMERICAN
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'8'"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        MARKED
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        9. NATIVE HAWAIIAN OR OTHER PACIFIC ISLANDER
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'9'"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        <u>ONLY ONE</u>
        
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        <div align="left">10. WHITE</div>
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'10'"/>
      </xsl:call-template>
    </tr>
    
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom: 0.5pt solid #000000;border-left:none;border-right:none;'>
        RACE
      </td>
      <td colspan="9" style='border-top:none;border-bottom: 0.5pt solid #000000;border-left:none;border-right:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        HOUSEHOLD
      </td>
      
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        11. AMERICAN INDIAN OR ALASKA NATIVE AND WHITE
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'11'"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        CONTACTS
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        12. ASIAN AND WHITE
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'12'"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        WHO
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        13. BLACK OR AFRICAN AMERICAN AND WHITE
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'13'"/>
      </xsl:call-template>
    </tr>
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom:none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:16.0pt;'>
      <td style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        MARKED
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        14. AMERICAN INDIAN OR ALASKA NATIVE AND BLACK OR
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'14'"/>
      </xsl:call-template>
    </tr>
    <tr>
      <td style='font-size:9.0pt;border-top:none;border-bottom: none;border-left:none;border-right:none;'>
        <u>TWO RACES</u>
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        &#160;&#160;&#160;&#160;&#160;&#160;AFRICAN AMERICAN
      </td>
      
    </tr>
    
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom: 0.5pt solid #000000;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom: none;' ></td>
    </tr>
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        
      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        <div align="left">15. BALANCE REPORTING MORE THAN ONE RACE</div>
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'15'"/>
      </xsl:call-template>
    </tr>

    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom: 0.5pt solid #000000;' ></td>
    </tr>
    
    <tr style='mso-height-source:userset;height:16.1pt;'>
      <td style='border-top:none;border-bottom:none;border-left:none;border-right:none;'>

      </td>
      <td colspan="4" style='font-size:9.0pt;border-top:none;border-bottom:none;border-left:none;border-right:none;vertical-align:middle;'>
        <div align="left">16. TOTAL (ADD ITEMS 6 THRU 15)</div>
      </td>
      <xsl:call-template name="PrintRow">
        <xsl:with-param name="currRowNumber" select="'16'"/>
      </xsl:call-template>
    </tr>

    <tr style='mso-height-source:userset;height:2.83pt;'>
      <td colspan="10" style='border-left:none;border-right:none;border-top:none;border-bottom: 0.5pt solid #000000;' ></td>
    </tr>
       
    <tr style='mso-height-source:userset;height:40.0pt;'>
      <td colspan="10" style='font-size:7.0pt;border-right:none;border-left:none;'>
        17. REMARKS <br/><xsl:value-of select="/Submissions/Submission/Remarks"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:25.2pt;'>
      <td colspan="2"  style='font-size:9.0pt;border-left:none'>
        DATE
        <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
      <td colspan="2" style='font-size:9.0pt'>
        TITLE
      </td>
      <td colspan="6" style='font-size:9.0pt;border-right:none'>
        SIGNATURE
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:25.2pt;'>
      <td colspan="2" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none'>
        STAMP/CERTIFY DATE
        <br/><span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td colspan="2" style='font-size:9.0pt;border-bottom:2.0pt solid;border-left:none;font-size:8.0pt'>
        LAST UPDATED BY
        <br/><span style='text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
        </span>
      </td>
      <td colspan="6" style='font-size:9.0pt;border-right:none;border-bottom:2.0pt solid;'>
        LAST UPDATED ON
        <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:8.0pt;'>
      <td colspan="3" style='align:left;font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'>
        FORM FNS-101 (12-08) Previous editions are obsolete.
      </td>
      <!--<td colspan="1" width="1"  style='width:10px;font-size:16.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'>
        <div align="center"> SBU </div>
      </td>-->
      <td colspan="5" style='align:justify;font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'>
        <div style='text-align:justify'> No further monies or other benefits may be paid out under these</div>
      </td>
      <td colspan="2" style='align:left;font-size:6.0pt;border-right:none;border-top:2.0pt solid;border-bottom:none;border-left:none'>
        <div align="left">
          Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>         
        </div>
        
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:33.0pt;'>
      <td colspan="2" style='align:left;font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'>
        NDB Electronic Version
      </td>
      <td colspan="1" style='width:10px;font-size:16.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'>
        <div align="center"> SBU </div>
      </td>
      <td colspan="5" style='align:justify;font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'>
        <div style='text-align:justify'>programs unless this report is completed and filed in accordance with Title VI of the Civil Rights Act of 1964 and USDA implementing regulations.</div>
      </td>
      <td colspan="2" style='align:left;font-size:6.0pt;border-right:none;border-top:none;border-bottom:none;border-left:none'>
        
         Page 1 of 1
       

      </td>
    </tr>
    
    
</xsl:template>

<xsl:template name="PrintRow">
    <xsl:param name="currRowNumber"/>
    <xsl:choose>
      <xsl:when test="$currRowNumber !='16'">
        <td colspan="2">
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </td>
        <td style='border-top:none;border-bottom:none;border-left:none;border-right:none;'></td>
        <td colspan="2">
          <xsl:attribute name="style">
            <xsl:value-of select="'font-weight:bold;text-align:right;vertical-align:middle;color:blue;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </td>
       
      </xsl:when>
      <xsl:otherwise>
        <td colspan="2">
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='1']/@Value,'#,##0','number')"/>
        </td>
        <td style='border-top:none;border-bottom:none;border-left:none;border-right:none;'></td>
        <td colspan="2">
          <xsl:attribute name="style">
            <xsl:value-of select="'text-align:right;vertical-align:middle;'" />
          </xsl:attribute>
          <xsl:value-of select="format-number(/Submissions/Submission/SubmissionData/Row[@RowNumber=$currRowNumber]/Column[@ColumnOrder='2']/@Value,'#,##0','number')"/>
        </td>
        
      </xsl:otherwise>
    </xsl:choose>
</xsl:template>



 


<xsl:template name="footer1">
    <!--  <tr style='mso-height-source:userset;height:28.0pt;'> 
    <td colspan="11" style='border-left:none;border-right:none;font-style:italic;'>
     NOTE:&#160;&#160;&#160; Total number of participating households should agree with the date reported on the respective monthly
     report (July) submitted for the Food Stamp Program (Form FNS-388A) or the Food Distribution Program on Indian Reservations
      (Form FNS-152).    
    </td>
  </tr> -->

    <tr style='mso-height-source:userset;height:54.0pt;'>
      <td colspan="11" style='border-left:none;'>
        17. REMARKS<br/>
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
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:28.0pt;'>
      <td colspan="1" style='border-left:none;'>
        DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
      <td colspan="4" style=''>TITLE</td>
      <td colspan="18" style='border-right:none;'>SIGNATURE</td>
    </tr>

    <tr style='mso-height-source:userset;height:28.3pt;'>
      <td colspan="1" style='border-left:none;border-bottom: 2pt solid;'>
        STAMP/CERTIFY DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td colspan="4" style=''>
        LAST UPDATED BY
        <br/><span style='text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
        </span>
      </td>
      <td colspan="18" style='border-right:none;'>
        LAST UPDATED ON
        <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
    </tr>
  </xsl:template>
  
<xsl:template name="footer2">
    <xsl:param name="currPageNumber" />
    <tr style='mso-height-source:userset;height:10.2pt;'>
      <td colspan="1" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>
        <xsl:choose>
          <xsl:when test= "/Submissions/Submission/Time/ForCYMonth/@FiscalYear >= 2009">
            <xsl:text >FORM FNS-101 (12-08)</xsl:text>
          </xsl:when>
          <xsl:otherwise >
            <xsl:text >FORM FNS-101 (10-06)</xsl:text>
          </xsl:otherwise>
        </xsl:choose>
      </td>
      <!--  <td colspan="1" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-101 (10-06) </td> -->
      <td colspan="5" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>
        No further monies or other benefits may be paid out under these programs unless this report
      </td>
      <td colspan="2" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
      <td colspan="15" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>SBU</td>
    </tr>
    <tr style='mso-height-source:userset;height:10.2pt;'>
      <td colspan="1" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
      <td colspan="5" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        is completed and filed as authorized by existing law (Title VI of the Civil Rights Act of 1964)
      </td>
      <td colspan="2" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        Page <xsl:value-of select="$currPageNumber" /> of <xsl:value-of select="$totalPage" />
      </td>
    </tr>
  </xsl:template>

</xsl:stylesheet>

  