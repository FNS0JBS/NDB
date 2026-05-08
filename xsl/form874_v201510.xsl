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
  
  <!--++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++-->
  
  <xsl:variable name="totalRow">
       <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row)" />
  </xsl:variable>
  
  <xsl:variable name="HtmlPage1Rows">8</xsl:variable>  
  <xsl:variable name="HtmlPage2Rows">20</xsl:variable>
  <xsl:variable name="HtmlPage1HeaderRows">11</xsl:variable>
  <xsl:variable name="HtmlPage2HeaderRows">11</xsl:variable>
  <xsl:variable name="totalPage">
    <xsl:choose>
      <xsl:when test="$totalRow &gt; $HtmlPage1Rows">
        <xsl:value-of select="ceiling(($totalRow - $HtmlPage1Rows) div $HtmlPage2Rows) + 1" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="1" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>

  <xsl:variable name="Footer1Rows">4</xsl:variable>
  <xsl:variable name="Footer2Rows">2</xsl:variable>
  
  
  <!--+++++++++++++++++++++++++++++++++++++++++++++++-->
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
	margin:.75in .7in .75in .7in;
	mso-horizontal-page-align:center;
	mso-header-margin:.3in;
	mso-footer-margin:.3in;
	mso-page-orientation:landscape;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	width:650.88pt}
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
	border:0.5pt solid #c0c0c0; 
	padding:3pt;
	mso-ignore:padding;
	color:windowtext;
	mso-generic-font-family:auto;
	mso-font-charset:0;
	<!--mso-number-format:"#,##0_);\(#,##0\)";-->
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
      &lt;x:Scale>80&lt;/x:Scale>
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
       &lt;x:Scale>80&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
                </xsl:text>
                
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
          <table width="650.88" cellspacing="0">
            <col style="mso-width-source:userset;width:233pt"/>
            <col style="mso-width-source:userset;width:80pt"/>
            <col style="mso-width-source:userset;width:84pt"/> 
            <col style="mso-width-source:userset;width:43pt"/>
            <col style="mso-width-source:userset;width:43pt"/> 
            
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>
            <col style="mso-width-source:userset;width:84pt"/>

            <col style="mso-width-source:userset;width:84pt"/>

            
            
            <xsl:call-template name="pageheader" />
            <xsl:call-template name="columnHeader" />
            
            <xsl:call-template name="displayRawData"/>
            
            
            <xsl:call-template name="printTotalSFA"/>
            <xsl:call-template name="printTotals"/>
           
            <xsl:call-template name="footer2"/>
        </table>
      </body>
    </html>
  </xsl:template>

  <xsl:template name="pageheader">

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:15pt;'>  
      <td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:15.6pt;font-weight:bold;'> 
      <td colspan="11" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">Local Education Agency Second Review of Applications</div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15.6pt;'>
      <td colspan="1" style='border-left:none;border-bottom:none;'>1. STATE</td> <!--This td had width , width:14.0pt;-->
      <td colspan="1" style='border-bottom:none;'>2. PROGRAM</td>
      <td colspan="1" style='border-bottom:none'>3. AGENCY CODE </td>
      <td colspan="4" style='border-bottom:none;border-right:none;'>4. NAME &amp; ADDRESS OF STATE AGENCY</td>
      <td colspan="4" style='border-bottom:none;border-right:none;'>5. REPORTING YEAR</td>
    </tr>    
    
    <tr style='mso-height-source:userset;height:14.4pt;'>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>  
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>&#160;<xsl:value-of select="/Submissions/Submission/DistributionAgency/@DistributionAgencyId"/>
      </td>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>
      </td>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@AgencyId"/>
      </td>
      <td colspan="4" rowspan = "4" style='border-top:none;vertical-align:bottom;font-weight:bold; font-size:7pt;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@Name"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/><br/>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address1"/><br/>
        <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2) > 0" >
          &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address2"/><br/>
        </xsl:if>
        <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3) > 0" >
          &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Address3"/><br/>
        </xsl:if>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@City"/> &#160;
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>
        <xsl:if test="string-length(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip) > 0" >
          , <xsl:value-of select="substring(/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Zip,1,7)"/>
        </xsl:if>
      </td>
      <td colspan="4" rowspan = "4" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;font-weight:bold;'>
        School Year <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear -1"/>-<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>
      </td>
    </tr>
    
    <tr style='mso-height-source:userset;height:14.4pt;'>
    </tr>
    <tr style='mso-height-source:userset;height:14.4pt;'>
    </tr>
    <tr style='mso-height-source:userset;height:14.4pt;'>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
         <td colspan ="11" style='border-left:none;border-right:none'></td>
    </tr>
    
    <tr style='mso-height-source:userset;height:15pt;'>
         <td colspan ="11" style='border-left:none;border-right:none'></td>
    </tr>

  </xsl:template>

  <xsl:template name="columnHeader">   

    <tr style='mso-height-source:userset;height:135pt;'>
     
        <td colspan="1" style='vertical-align:middle;text-align:left;font-weight:bold;'>
            State Agency
        </td>
        <td colspan="1" style='vertical-align:middle;text-align:center;font-weight:bold;'>
            SFA/LEA ID
        </td>
        <td colspan="1" style='vertical-align:middle;text-align:center;font-weight:bold;'>
            SFA/LEA Name
        </td>
        <td colspan="1" style='vertical-align:middle;text-align:center;font-weight:bold;'>
            School Year From
        </td>
        <td colspan="1" style='vertical-align:middle;text-align:center;font-weight:bold;'>
            School Year To
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-1. Total Number of Schools in LEA
        </td>
        <td colspan="1" style='vertical-align:middle;text-align:center;font-weight:bold;'>
            1-2. Total Number of Enrolled Students in LEA
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-3. Total number of applications (Report all applications subject to second review)
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-4. Total number of applications with changed eligibility determinations (Report all applications resulting in a changed determination due to the second review process)
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 1. NO CHANGE
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 2. Changed to REDUCED PRICE
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 2. Changed to REDUCED PRICE a. Incomplete application error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 2. Changed to REDUCED PRICE b. Categorical eligibility error
        </td>       
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 2. Changed to REDUCED PRICE c. Gross income calculation error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 2. Changed to REDUCED PRICE d. Other error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 3. Changed to PAID
        </td>      
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 3. Changed to PAID a. Incomplete application error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 3. Changed to PAID b. Categorical eligibility error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 3. Changed to PAID c. Gross income calculation error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5A. Results of Second Review by Initial Eligibility Determination Benefit Type: FREE 3. Changed to PAID d. Other error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 1. NO CHANGE
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 2. Changed to FREEs
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 2. Changed to FREE a. Incomplete application error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 2. Changed to FREE b. Categorical eligibility error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 2. Changed to FREE c. Gross income calculation error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 2. Changed to FREE d. Other error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 3. Changed to PAID
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 3. Changed to PAID a. Incomplete application error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 3. Changed to PAID b. Gross income calculation error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5B. Results of Second Review by Initial Eligibility Determination Benefit Type: REDUCED PRICE 3. Changed to PAID c. Other error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID 1. NO CHANGE
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID 2. Changed to FREE
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID 2. Changed to FREE a. Incomplete application error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID 2. Changed to FREE b. Categorical eligibility error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID 2. Changed to FREE c. Gross income calculation error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID 2. Changed to FREE d. Other error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID 3. Changed to REDUCED PRICE
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID  3. Changed to REDUCED PRICE a. Incomplete application error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID  3. Changed to REDUCED PRICE b. Categorical eligibility error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID  3. Changed to REDUCED PRICE c. Gross income calculation error
        </td>
        <td colspan="1" style='vertical-align:middle;font-weight:bold;'>
            1-5C. Results of Second Review by Initial Eligibility Determination Benefit Type: PAID  3. Changed to REDUCED PRICE d. Other error
        </td>
    
    </tr>
  </xsl:template>
    

  <xsl:template name="footer2">
    <xsl:param name="currPageNumber" />
    
    <tr style='mso-height-source:userset;height:10.179pt;'>
        <td colspan="2" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>
            <!-- FORM FNS-874 (10-15) -->
        </td>
        <td colspan="7" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'></td>
        <td colspan="2" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
            Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
        </td>
    </tr>
    
    <tr style='mso-height-source:userset;height:10.179pt;'>
        <td colspan="2" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
            <!-- FPRS Electronic Version -->
        </td>
        <td colspan="7" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
        <td colspan="2" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>       
            Page 1 of 1
        </td>
    </tr>
  </xsl:template>

  <xsl:template name="pagebreak">
    <PageBreaks />     
  </xsl:template>

  <!-- Template for Total SFAs-->
  <xsl:template name="printTotalSFA">
    <tr style='mso-height-source:userset;vertical-align:middle;height:15.0pt;'>
      <td colspan="1" style='text-align:left;vertical-align:bottom;'>Total SFAs</td>
      <!--<td colspan="1" style='text-align:left;vertical-align:bottom;'></td>-->
      <td colspan="1" style='text-align:left;vertical-align:bottom;'>
        <span >
          <!--old style used was: style='font-weight:bold;'-->
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='3']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>
  
  <!-- Template for Totals-->
  <xsl:template name="printTotals">
    <tr style='mso-height-source:userset;height:15.0pt;'>
      <td colspan="1" style='vertical-align:bottom;text-align:left;border-bottom:none;'>
        Totals
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>      
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='6']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='7']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='8']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='9']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='10']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='11']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='12']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='13']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='14']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='15']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='16']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='17']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='18']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='19']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='20']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='21']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='22']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='23']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='24']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='25']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='26']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='27']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='28']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='29']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='30']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='31']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='32']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='33']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='34']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='35']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='36']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='37']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='38']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='39']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='40']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='41']/@Value"/>
        </span>
      </td>
      
    </tr>
  </xsl:template>


  <xsl:template name="displayRawData">
      
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
    <tr style='mso-height-source:userset;height:22.2pt;'>
        
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'>
            <xsl:value-of select="Column[@ColumnOrder=2]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'>
            <xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'>
            <xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=8]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=9]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=10]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=11]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=12]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=13]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=14]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=15]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=16]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=17]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=18]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=19]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=20]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=21]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=22]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=23]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=24]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=25]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=26]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=27]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=28]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=29]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=30]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=31]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=32]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=33]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=34]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=35]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=36]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=37]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=38]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=39]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=40]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=41]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
            <xsl:value-of select="Column[@ColumnOrder=42]/@TextValue" />
        </td>

        
      </tr>
    </xsl:for-each>
  </xsl:template>
    
</xsl:stylesheet>