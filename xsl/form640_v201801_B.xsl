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
  <!--++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++++-->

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
        <!--<xsl:value-of select="$HtmlPage1Rows + $HtmlPage1HeaderRows" />--> <!--This was original code-->
        <xsl:value-of select="$HtmlPage1HeaderRows + $HtmlPage1Rows + $Footer1Rows + $Footer2Rows" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="  ( $HtmlPage1HeaderRows + $HtmlPage1Rows + $Footer1Rows + $Footer2Rows) + ($HtmlPage2HeaderRows + $HtmlPage2Rows  +$Footer2Rows) * ($currPageNumber - 1) " />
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
                <!--<xsl:call-template name="ExcelPageBreaks">
                  <xsl:with-param name="currPageNumber" select="1" />
                </xsl:call-template>-->
                <!--Raj6.22-->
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
            
            
            <col style="mso-width-source:userset;width:150.000pt"/>    
            <col style="mso-width-source:userset;width:150.000pt"/>    
            <col style="mso-width-source:userset;width:150.000pt"/>    
            
            <col style="mso-width-source:userset;width:45.000pt"/>            
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>            
            <col style="mso-width-source:userset;width:45.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>            
            <col style="mso-width-source:userset;width:45.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/> 
            <col style="mso-width-source:userset;width:45.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>            
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>            
            <col style="mso-width-source:userset;width:65.000pt"/>            
            <col style="mso-width-source:userset;width:65.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>                                                        
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>            
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>            
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>            
            <col style="mso-width-source:userset;width:45.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>                                                       
            <col style="mso-width-source:userset;width:65.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>                                                       
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
            <col style="mso-width-source:userset;width:45.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>                                                        
            <col style="mso-width-source:userset;width:65.000pt"/>                                                        
            <col style="mso-width-source:userset;width:65.000pt"/>                                                       
            <col style="mso-width-source:userset;width:65.000pt"/> 
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>            
            <col style="mso-width-source:userset;width:65.000pt"/>                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>            
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>                                                       
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>
            <col style="mso-width-source:userset;width:65.000pt"/>

            <xsl:call-template name="pageheader" />
            <!--<xsl:call-template name="columnHeader" />
            <xsl:call-template name="printRow" />
            
            <xsl:if test="$totalRow = 0 ">
              <xsl:call-template name="footer1" />
              <xsl:call-template name="footer2"/>
            </xsl:if>

            <tr style="page-break‐after: always" >
              <td colspan="12">                    
              </td>
            </tr>-->
            <xsl:call-template name="columnHeader" />                    
            <xsl:call-template name="displayRawData"/>
            <xsl:call-template name="footer2"/> <!--Raj_6.22-->
        </table>
      </body>
    </html>
  </xsl:template>

  <xsl:template name="pageheader">
    
    <tr style='mso-height-source:userset;height:11.277pt;'>
      <td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <!--<small>TEST ONLY - OMB APPROVED NO. 0584-0026</small>-->
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:11.277pt;'>  
      <td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <!--TEST ONLY - Expiration Date: 04/30/2016-->       
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:11.976pt;'>
      <td colspan="1" style='border-left:none;border-bottom:none;'>1. STATE</td> 
      <td colspan="1" style='border-bottom:none;'>2. PROGRAM</td>
      <td colspan="3" style='border-bottom:none'>3. AGENCY CODE </td>
      <td colspan="4" style='border-bottom:none;border-right:none;'>4. NAME &amp; ADDRESS OF STATE AGENCY</td>
      <td colspan="2" style='border-bottom:none;border-right:none;'>5. REPORTING YEAR</td>
    </tr>    
    
    <tr style='mso-height-source:userset;height:11.976pt;'>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>        
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/Geographic[@Level='US']/US/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Region']/Region/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='State']/State/@ShortName"/>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@State"/>&#160;<xsl:value-of select="/Submissions/Submission/DistributionAgency/@DistributionAgencyId"/>
      </td>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
        &#160;&#160;<xsl:value-of select="/Submissions/Submission/Program/@ProgramId"/>
      </td>
      <td colspan="3" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>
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
      <td colspan="2" rowspan = "4" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;font-weight:bold;'>
        School Year <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear -1"/>-<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>
    </td>
     
    </tr>
    
    <tr style='mso-height-source:userset;height:11.976pt;'>

    </tr>
    <tr style='mso-height-source:userset;height:11.976pt;'>

    </tr>
    <tr style='mso-height-source:userset;height:16.067pt;'>

    </tr>
    
    <tr style='mso-height-source:userset;height:17.964pt;'>
         <td colspan ="11" style='border-left:none;border-right:none'></td>
    </tr>

  </xsl:template>

  <xsl:template name="columnHeader">  
    
    <tr style='mso-height-source:userset;height:30.00pt;'>
      <td colspan="2"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'></td>
      <td colspan="47" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'></td>
      <td colspan="35" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3. School Breakfast Program</td>
      <td colspan="36" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4. National School Lunch Program</td>      
      <td colspan="8"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5. Afterschool Snack Program<!--<i>B5. Afterschool Snack Program</i>--></td>

    </tr>    
    <!--Header 1 ends-->
    
    <tr style='mso-height-source:userset;height:30.00pt;'>
      <td colspan="2"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>B1. General SFA Information</td>
      <td colspan="47" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;word-wrap:initial;'>B2. General School Information</td>
      <td colspan="11" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1. Meal Service Information</td>
      <td colspan="10" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2. Day of Review</td>
      <td colspan="10" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3. Review Period</td>
      <td colspan="4"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-4. Recalculation</td>
      <td colspan="10" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1. Meal Service Information</td>      
      <td colspan="11" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2. Day of Review</td>      
      <td colspan="11" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3. Review Period</td>
      <td colspan="4"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-4. Recalculation</td>
      <td colspan="4"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-1. Day of Review</td>
      <td colspan="4"  style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-2. Review Period</td>
      
    </tr>
    <!--Header 2 ends-->

    <!--style='mso-height-source:userset;height:92.00pt;'-->
    <tr style='mso-height-source:userset;height:113.25pt;'>    
    
     <td colspan="1"  rowspan="2" style='white-space:nowrap;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B1-1. SFA ID #</td>
     <td colspan="1"  rowspan="2" style='white-space:nowrap;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B1-2. SFA Name</td>
     <td colspan="1"  rowspan="2" style='white-space:nowrap;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-1. School Name</td>
     <td colspan="10" rowspan="1" style='white-space:nowrap;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2. Type of School (Enter one [1] for all that apply)</td>      
     <td colspan="7"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3. Special Provision Options 1, 2 and 3 (Complete Fields as Applicable)</td>      
     <td colspan="5"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-4. Community Eligibility Provision (Complete Fields as Applicable)</td>
     <td colspan="6"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-5. Food Service System (Select [1] all that apply)</td>
     <td colspan="6"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-6. CN Programs Offered (Select [1] all that apply)</td>      
     <td colspan="5"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-7. Nonprogram Foods (Select [1] all that apply)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;white-space:nowrap;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-8.OVS (Select [1] if Yes)</td>
     <td colspan="6"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-9. Targeted Menu Review (DSAT) (Select [1] all that apply)</td>
     <td colspan="4"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1A. Location of Meal Service (Select [1] all that apply)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1B. # of points where meal counts are taken</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1C. Total # of students with program access</td>
     <td colspan="4"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1D. Meal Patterns utilized in the school (Select [1] all that apply)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1E. Review Period: # Serving days</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2A. Total # of Meals Served</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2B. # of Ineligibles and/or Second Meals Counted</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2C. # Meals Served Missing Meal Components</td>
     <td colspan="4"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2D. # Incomplete Meals (By Violation Type, leave blank if NA)</td>
     <td colspan="3"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2E. Difference (+/-) between SFA and SA Meal Count (#)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3A. Total # of Meals Served</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3B. # of Ineligibles and/or Second Meals Counted</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3C. # Meals Served Missing Meal Components</td>
     <td colspan="4"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3D. # Incomplete Meals (By Violation Type, leave blank if NA)</td>
     <td colspan="3"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3E. Difference (+/-) between SFA and SA Meal Count (#)</td>
     <td colspan="2"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-4A. Was Recalculation necessary? (Select [1] type below if Yes])</td>
     <td colspan="2"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-4B. In what area was the violation? (Select [1] all that apply)</td>
     <td colspan="3"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1A. Location of Meal Service (Check [1] all that apply)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1B. # of points where meal counts are taken</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1C. Total # of students with program access</td>
     <td colspan="4"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1D. Meal Patterns utilized in the school (Select [1] all that apply)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1E. Review Period: # Serving days</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2A. Total # of Meals Served</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2B. # of Ineligibles and/or Second Meals Counted</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2C. # Meals Served Missing Meal Components</td>
     <td colspan="5"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2D. # of Incomplete Meals (By Violation Type, leave blank if NA)</td>
     <td colspan="3"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2E. Difference (+/-) between SFA and SA Count (#)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3A. Total # of meals served</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3B. # of Ineligibles and/or Second Meals Counted</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3C. # Meals Served Missing Meal Components</td>
     <td colspan="5"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3D. # Incomplete Meals (By Violation Type, leave blank if NA)</td>
     <td colspan="3"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3E. Difference (+/-) between SFA and SA Count (#)</td>
     <td colspan="2"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-4A. Was Recalculation necessary? (Select [1] type below if Yes]</td>
     <td colspan="2"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-4B. In what area was the violation? (Select [1] all that apply)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-1A. Total # of Snacks Served</td>
     <td colspan="3"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-1B. Counting and Claiming Consolidation Errors (# +/-)</td>
     <td colspan="1"  rowspan="2" style='mso-rotate:90;vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-2A. Total # of Snacks Served</td>
     <td colspan="3"  rowspan="1" style='vertical-align:bottom;text-align:center;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-2B. Counting and Claiming Consolidation Errors (# +/-)</td>
    </tr>
    <!--Header 3 ends-->
    
    <tr style='mso-height-source:userset;height:102.75pt;'>
      <!--
      some useful features: 
      <td white-space:nowrap;>
      <span style='Color:Maroon; font-weight:bold;transform: rotate(-90.0deg);'>SFA ID</span>
      </td>
      -->
      
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2A. Public</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2B. Private</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2C. charter</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2D. Regular</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2E. Boarding</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2F. RCCI</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2G. Pricing</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2H. Closed Campus</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2I. Traditional Schedule</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-2J. Single Track</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3A. Option Being Used (Enter 1, 2, or 3)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3B. Base Year (Select [1] if in base year)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3C. Non-Base Year ([1] if not in base year)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3D. SFA Calculated Free Claiming % or Funding Level</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3E. SA Calculated Free Claiming % or Funding Level</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3F. SFA Calculated Reduced Price Claiming % or Funding Level</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-3G. SA Calculated Reduced Price Claiming % or Funding Level</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-4A. District-Wide ([1] if CEP district-wide)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-4B. SFA Calculated ISP (#)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-4C. SA Verified ISP (#)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-4D. SFA Calculated Free Claiming %</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-4E. SA Calculated Free Claiming %</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-5A. FSMC</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-5B. Vended</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-5C. Self Prep (On-Site Prep)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-5D. Self Prep (Pre-Packaged Satellite)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-5E. Self Prep (Base/Central Kitchen)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-5F. Self Pep (Bulk Satellite)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-6A. NSLP</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-6B. SBP</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-6C. SMP</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-6D. SSO</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-6E. Afterschool Snack</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-6F. FFVP</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-7A. Adult Meals</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-7B. Vending to other CN sites</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-7C. Catering</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-7D. A la Carte</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-7E. Other</td>    
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-9A. Yes</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-9B. High Risk</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-9C. Option 1</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-9D. Option 2</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-9E. Option 3</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B2-9F. Option 4</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1A(a). Cafeteria (Traditional Service)</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1A(b). Breakfast in the Classroom</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1A(c). Grab and Go</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1A(d). Other</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1D(a). Pre-K Age/Grade Group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1D(b). K-5 Age/Grade Group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1D(c). 6-8 Age/Grade Group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-1D(d). 9-12 Age/Grade Group</td>  
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2D(a). Milk Type</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2D(b). Food Quantities</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2D(c). Whole Grain Rich Foods</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2D(d). Dietary Specifications</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2E(a). Free</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2E(b). Reduced-Price</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-2E(c). Paid</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3D(a). Milk Type</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3D(b). Food Quantities</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3D(c). Whole Grain Rich Foods</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3D(d). Dietary Specifications</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3E(a). Free</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3E(b). Reduced-Price</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-3E(c). Paid</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-4A(a). Partial</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-4A(b). Full</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-4B(a). Performance Standard 1</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B3-4B(b). Performance Standard 2</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1A(a). Cafeteria</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1A(b). Classroom</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1A(c). Other</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1D(a). Pre-K Age/Grade Group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1D(b). K-5 Age/Grade Group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1D(c). 6-8 Age/Grade Group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-1D(d). 9-12 Age/Grade Group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2D(a). Milk Type</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2D(b). Vegetable Sub-group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2D(c). Food Quantities</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2D(d). Whole Grain Rich Foods</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2D(e). Dietary Specifications</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2E(a). Free</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2E(b). Reduced-Price</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-2E(c). Paid</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3D(a). Milk Type</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3D(b). Vegetable Sub-group</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3D(c). Food Quantities</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3D(d). Whole Grain Rich Foods</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3D(e). Dietary Specifications</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3E(a). Free</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3E(b). Reduced-Price</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-3E(c). Paid</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-4A(a). Partial</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-4A(b). Full</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-4B(a). Performance Standard 1</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B4-4B(b). Performance Standard 2</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-1B(a). Free</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-1B(b). Reduced-Price</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-1B(c). Paid</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-2B(a). Free</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-2B(b). Reduced-Price</td>
     <td colspan="1" style='mso-rotate:90;vertical-align:bottom;border-bottom:none;font-weight:bold;font-size:11pt;font-family:calibri;'>B5-2B(c). Paid</td>      
      
    </tr>
    <!--Header 4 ends-->   
    
    
  </xsl:template>
    
  <xsl:template name="printRow">    
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">

      <xsl:variable name="currPageNumber">
        <xsl:choose>
          <xsl:when test="position() &gt; $HtmlPage1Rows">
            <xsl:value-of select="ceiling((position() - $HtmlPage1Rows) div $HtmlPage2Rows) + 1" />
          </xsl:when>
          <xsl:otherwise>
            <xsl:value-of select="1" />
          </xsl:otherwise>
        </xsl:choose>
      </xsl:variable>

      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 1">
        <xsl:call-template name="pageheader" />
        <xsl:call-template name="columnHeader" />
      </xsl:if>

      <tr style='mso-height-source:userset;height:17.964pt;'>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=2]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" />
        </td>
       
      </tr>

      <xsl:if test="position() = $HtmlPage1Rows ">
        <xsl:call-template name="footer1" />
        <xsl:call-template name="footer2">
          <xsl:with-param name="currPageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak"/>
      </xsl:if>

      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 0 and position() > $HtmlPage1Rows">
        <xsl:call-template name="footer2">
          <xsl:with-param name="currPageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak"/>
      </xsl:if>

      <xsl:if test="(position()+2  = $totalRow)">

        <xsl:call-template name="printTotalSFA"/>
        <xsl:call-template name="printTotals"/>

        <xsl:choose>
          <xsl:when test="$totalRow &lt; $HtmlPage1Rows">
            <xsl:call-template name="footer1" />
            <xsl:call-template name="footer2">
              <xsl:with-param name="currPageNumber" select="$currPageNumber" />
            </xsl:call-template>
          </xsl:when>
          <xsl:otherwise>
            <xsl:call-template name="footer2">
              <xsl:with-param name="currPageNumber" select="$currPageNumber" />
            </xsl:call-template>
          </xsl:otherwise>
        </xsl:choose>
      </xsl:if>

    </xsl:for-each>
  </xsl:template>

  <xsl:template name="footer1">
    <tr style='mso-height-source:userset;height:0.0pt;'>
      <td colspan="11" style='border-left:none;border-right:none;font-style:italic;'>

      </td>
    </tr>

    <tr style='mso-height-source:userset;height:114.00pt;'><!--Raj-12/18/2013->Original height was : 166.210, Mai wanted 114pts, i.e. 190 pixels-->
      <td colspan="11" style='border-left:none;border-right:none;'>
        REMARKS<br/>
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

    <tr style='mso-height-source:userset;height:28.043pt;'>
      <td colspan="2" style='border-left:none;'>
        DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SignDate"/>
        </span>
      </td>
      <td ></td>      
      <td colspan="3" style=''></td>
      <td colspan="2"></td>
      <td colspan="2" style='border-right:none;'>SIGNATURE</td>
      <td colspan="1" style='border-left:none;border-right:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:28.343pt;'>
      <td colspan="2" style='border-left:none;border-bottom: 2pt solid;'>
        STAMP/CERTIFY DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td></td>
      <td colspan="3" style=''></td>
      <td colspan="2"></td>
      <td colspan="2" style='border-right:none;'>
        LAST UPDATED ON
        <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
      <td style='border-left:none;border-right:none;'></td>
    </tr>
  </xsl:template>

  <xsl:template name="footer2">
    <xsl:param name="currPageNumber" />
    
    <tr style='mso-height-source:userset;height:10.179pt;'>   
      
      <td colspan="3" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-640(01-18) SHEET B</td>
      <td colspan="5" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
      <td colspan="1"  style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'></td>
      
    </tr>
    
    <!--<tr style='mso-height-source:userset;height:10.179pt;'>
      <td colspan="2" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>FPRS Electronic Version</td>
      <td colspan="6" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>       
        Page <xsl:value-of select="$currPageNumber" />  of <xsl:value-of select="$totalPage" />
      </td>
      <td colspan="1" style='border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
    </tr>-->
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
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='3']/@Value"/>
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
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='10']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='11']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='12']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='13']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='14']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='15']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='16']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='17']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='18']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='19']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='20']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='21']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='22']/@Value"/>
        </span>
      </td>

      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='23']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='24']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='25']/@Value"/>
        </span>
      </td>


      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='26']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='27']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='28']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='29']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='30']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='31']/@Value"/>
        </span>
      </td>


      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='32']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='33']/@Value"/>
        </span>
      </td>


      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='34']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='35']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='36']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>


  <xsl:template name="displayRawData">
      
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
      
      <tr style='mso-height-source:userset;height:17.964pt;'>

        <!--RChandrawat - for SFA ID, SFA Name and School name(200 any-char), special formating "mso-number-format:"0\;"  with no ending quotes "-->
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'><xsl:value-of select="Column[@ColumnOrder=1]/@TextValue" /></td>        
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'><xsl:value-of select="Column[@ColumnOrder=2]/@TextValue" /></td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;mso-number-format:"\@";'><xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" /></td>
        
        <!--mso-number-format:"0\.00";--> <!--mso-number-format:"\@";-->
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=8]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=9]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=10]/@TextValue"/></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=11]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=12]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=13]/@TextValue" /></td>
        
        <!--<td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="format-number(Column[@ColumnOrder=14]/@TextValue,'0')" /></td>--><!--RChandrawat:this td used to have a number formatting property 'mso-number-format:"\@";', just like SFA id td (columnOrder3), I removed this to display this column value as numbers, and NOT string-->
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=14]/@TextValue" /></td> 
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=15]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=16]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=17]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=18]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=19]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=20]/@TextValue" /></td>
        
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=21]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=22]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=23]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=24]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=25]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=26]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=27]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=28]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=29]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=30]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=31]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=32]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=33]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=34]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=35]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=36]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=37]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=38]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=39]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=40]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=41]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=42]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=43]/@TextValue" /></td>        
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=44]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=45]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=46]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=47]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=48]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=49]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=50]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=51]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=52]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=53]/@TextValue" /></td>
                
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=54]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=55]/@TextValue" /></td>
        
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=56]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=57]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=58]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=59]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=60]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=61]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=62]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=63]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=64]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=65]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=66]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=67]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=68]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=69]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=70]/@TextValue" /></td>
        
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=71]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=72]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=73]/@TextValue" /></td>
        
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=74]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=75]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=76]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=77]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=78]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=79]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00";'><xsl:value-of select="Column[@ColumnOrder=80]/@TextValue" /></td>
        
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=81]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=82]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=83]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=84]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=85]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=86]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=87]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=88]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=89]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=90]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=91]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=92]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=93]/@TextValue" /></td>
                
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=94]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=95]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=96]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=97]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=98]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=99]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=100]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=101]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=102]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=103]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=104]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=105]/@TextValue" /></td>
                                                                     
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=106]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=107]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=108]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=109]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=110]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=111]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=112]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=113]/@TextValue" /></td>
                                                                     
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=114]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=115]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=116]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=117]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=118]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=119]/@TextValue" /></td>        
        <td colspan="1" style='text-align:right;vertical-align:bottom;'><xsl:value-of select="Column[@ColumnOrder=120]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=121]/@TextValue" /></td>
        
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=122]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=123]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=124]/@TextValue" /></td>
                                                                      
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=125]/@TextValue" /></td>
                                                                      
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=126]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=127]/@TextValue" /></td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;mso-number-format:"0\.00"'><xsl:value-of select="Column[@ColumnOrder=128]/@TextValue" /></td>
        
      </tr>
      
    </xsl:for-each>
    
  </xsl:template>
    
</xsl:stylesheet>