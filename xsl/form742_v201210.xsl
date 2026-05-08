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
                <xsl:call-template name="ExcelPageBreaks">
                  <xsl:with-param name="currPageNumber" select="1" />
                </xsl:call-template>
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
          <table width="650.88" cellspacing="0"><!--old width 650.88-->
            <!--<col style="mso-width-source:userset;width:22.071pt"/>-->
            <col style="mso-width-source:userset;width:56.15pt"/> <!--Old working width: 32.000-->     
            <col style="mso-width-source:userset;width:55.000pt"/>            <!--Old working width: 79.710-->

            <col style="mso-width-source:userset;width:40.000pt"/>    <!--Type of SFA: Public-->
            <col style="mso-width-source:userset;width:40.000pt"/>
            <col style="mso-width-source:userset;width:40.000pt"/>    <!--School Year From-->
            <col style="mso-width-source:userset;width:40.000pt"/>
            
            <!--<col style="mso-width-source:userset;width:59.938pt"/>
            <col style="mso-width-source:userset;width:197.543pt"/> --><!--Merge these 2 columns into one, for SFA name-->
            <col style="mso-width-source:userset;width:178.671pt"/>  <!--Old working width: 257.481-->
            <col style="mso-width-source:userset;width:60.000pt"/> <!--SFA City-->  <!--Readjust column width-->
            <col style="mso-width-source:userset;width:46.40pt"/><!--SFA Zip Code--> <!--Readjust column width-->
            
            <!--<col style="mso-width-source:userset;width:40.000pt"/>--><!--Type of SFA: Public--><!--
            <col style="mso-width-source:userset;width:40.000pt"/>            
            <col style="mso-width-source:userset;width:40.000pt"/>--><!--School Year From--><!--
            <col style="mso-width-source:userset;width:40.000pt"/>-->
            
            <col style="mso-width-source:userset;width:89.000pt"/>  <!--NEED TO READJUST--><!-- COLUMN L -->
            <col style="mso-width-source:userset;width:95.300pt"/>  <!--NEED TO READJUST--><!-- COLUMN M -->
            <!--++++++++++++++++++++++++++++++++++++++++++++++++-->

            <col style="mso-width-source:userset;width:93.500pt"/> <!--1-2. Total RCCIs (Do not include schools counted in 1-1) A. Number of Schools OR Institutions-->
            <col style="mso-width-source:userset;width:96.956pt"/>   
            <col style="mso-width-source:userset;width:101.862pt"/>
            <col style="mso-width-source:userset;width:89.257pt"/> <!-- COLUMN Q -->
            <col style="mso-width-source:userset;width:89.257pt"/><!-- COLUMN R -->            
            <col style="mso-width-source:userset;width:90.700pt"/>   <!--NEED TO READJUST-->            
            <col style="mso-width-source:userset;width:86.77pt"/>   <!-- COLUMN T -->
            <col style="mso-width-source:userset;width:93.508pt"/>  <!--NEED TO READJUST-->            
            <col style="mso-width-source:userset;width:86.77pt"/>   <!-- COLUMN V-->
            <col style="mso-width-source:userset;width:74.246pt"/>    <!-- COLUMN W-->    
            <col style="mso-width-source:userset;width:74.246pt"/>   <!-- COLUMN X-->

            <col style="mso-width-source:userset;width:80.802pt"/>   <!-- COLUMN Y-->           
            <col style="mso-width-source:userset;width:66.884pt"/>  <!-- COLUMN Z-->
            <col style="mso-width-source:userset;width:62.086pt"/>   <!-- COLUMN AA-->                      
            <col style="mso-width-source:userset;width:74.246pt"/>       <!-- COLUMN AB-->            
            <col style="mso-width-source:userset;width:60.909pt"/>    <!-- COLUMN AC-->
            <col style="mso-width-source:userset;width:86.77pt"/>   <!-- COLUMN AD-->
            <col style="mso-width-source:userset;width:78.735pt"/>  <!-- COLUMN AE-->    
            <col style="mso-width-source:userset;width:130.380pt"/><!-- COLUMN AF-->        
            <col style="mso-width-source:userset;width:133.916pt"/>  <!-- COLUMN AG-->

            <col style="mso-width-source:userset;width:224.823pt"/> <!-- COLUMN AH-->       
            <col style="mso-width-source:userset;width:115.779pt"/>  <!-- COLUMN AI-->   
            <col style="mso-width-source:userset;width:105.498pt"/>   <!-- COLUMN AJ-->      
            <col style="mso-width-source:userset;width:97.618pt"/>  <!-- COLUMN AK-->        
            <col style="mso-width-source:userset;width:67.510pt"/>   <!-- COLUMN AL-->
            <col style="mso-width-source:userset;width:67.510pt"/>     <!-- COLUMN AM-->
            <col style="mso-width-source:userset;width:68.152pt"/>     <!-- COLUMN AN-->
            <col style="mso-width-source:userset;width:68.152pt"/>    <!-- COLUMN AO-->
            <col style="mso-width-source:userset;width:91.410pt"/>    <!-- COLUMN AP-->

            <col style="mso-width-source:userset;width:82.094pt"/> <!-- COLUMN AQ-->
            <col style="mso-width-source:userset;width:89.65pt"/> <!-- COLUMN AR-->
            <col style="mso-width-source:userset;width:86.066pt"/> <!-- COLUMN AS-->        
            <col style="mso-width-source:userset;width:86.066pt"/> <!-- COLUMN AT-->          
            <col style="mso-width-source:userset;width:110.232pt"/><!-- COLUMN AU-->          
            <col style="mso-width-source:userset;width:92.98pt"/><!-- COLUMN AV-->         
            <col style="mso-width-source:userset;width:96.47pt"/><!-- COLUMN AW-->
            <col style="mso-width-source:userset;width:151.64pt"/><!-- COLUMN AX-->            
            <col style="mso-width-source:userset;width:90.93pt"/><!-- COLUMN AY-->       
            <col style="mso-width-source:userset;width:79.39pt"/><!-- COLUMN AZ-->

            <col style="mso-width-source:userset;width:96.47pt"/> <!-- COLUMN BA-->
            <col style="mso-width-source:userset;width:79.39pt"/><!-- COLUMN BB-->
            <col style="mso-width-source:userset;width:61.17pt"/>  <!-- COLUMN BC-->
            <col style="mso-width-source:userset;width:87.44pt"/>  <!-- COLUMN BD-->
            <col style="mso-width-source:userset;width:84.96pt"/> <!-- COLUMN BE-->
            <col style="mso-width-source:userset;width:97.09pt"/>  <!-- COLUMN BF-->
            <col style="mso-width-source:userset;width:97.09pt"/>    <!-- COLUMN BG-->
            <col style="mso-width-source:userset;width:87.44pt"/>   <!-- COLUMN BH-->
            <col style="mso-width-source:userset;width:87.44pt"/>    <!-- COLUMN BI-->
            <col style="mso-width-source:userset;width:87.44pt"/>    <!-- COLUMN BJ-->
            <col style="mso-width-source:userset;width:87.44pt"/>    <!-- COLUMN BK-->

            <col style="mso-width-source:userset;width:66.15pt"/> <!-- COLUMN BL-->
            <col style="mso-width-source:userset;width:66.15pt"/>  <!-- COLUMN BM-->
            <col style="mso-width-source:userset;width:86.69pt"/><!-- COLUMN BN-->
            <col style="mso-width-source:userset;width:86.69pt"/><!-- COLUMN BO-->          
            <col style="mso-width-source:userset;width:70.19pt"/> <!-- COLUMN BP-->          
            <col style="mso-width-source:userset;width:70.19pt"/><!-- COLUMN BQ-->         
            <col style="mso-width-source:userset;width:79.39pt"/>  <!-- COLUMN BR-->
            <col style="mso-width-source:userset;width:79.39pt"/> <!-- COLUMN BS-->
            <col style="mso-width-source:userset;width:86.69pt"/> <!-- COLUMN BT-->
            <col style="mso-width-source:userset;width:86.69pt"/>  <!-- COLUMN BU-->
            <col style="mso-width-source:userset;width:86.69pt"/>   <!-- COLUMN BV-->
            <col style="mso-width-source:userset;width:86.69pt"/><!-- COLUMN BW-->

            <col style="mso-width-source:userset;width:86.69pt"/>  <!-- COLUMN BX-->
            <col style="mso-width-source:userset;width:86.69pt"/><!-- COLUMN BY-->
            <col style="mso-width-source:userset;width:86.69pt"/><!-- COLUMN BZ-->
            <col style="mso-width-source:userset;width:86.69pt"/>    <!-- COLUMN CA-->
            <col style="mso-width-source:userset;width:62.81pt"/>    <!-- COLUMN CB-->
            
           <xsl:call-template name="pageheader" />
            
            <!--CR36236 Release 6.26 : DEV - Remove the page breaks from the FNS-742 Excel output (RChandrawat on 09/05/2017)-->
            
            <!-- <xsl:call-template name="columnHeader" />
            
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

            <xsl:call-template name="footer1" />
            <xsl:call-template name="footer2"/>
            
        </table>
      </body>
    </html>
  </xsl:template>

  <xsl:template name="pageheader">


    <tr style='mso-height-source:userset;height:11.277pt;'>
      <td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <!--OMB APPROVED NO. 0584-0026-->         <!--CR 30336 Release 6.18 : RChandrawat on 2016/06/29-->
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:11.277pt;'>  
      <td colspan="11" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <!--Expiration Date: 04/30/2016-->             <!--CR 30336 Release 6.18 : RChandrawat on 2016/06/29-->
      </td>
    </tr>
    
    
    <tr style='mso-height-source:userset;height:19.161pt;font-weight:bold;'> 
      <td colspan="11" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">School Food Authority (SFA) Verification Collection Report</div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:11.976pt;'>
      <td colspan="1" style='border-left:none;border-bottom:none;'>1. STATE</td> <!--This td had width , width:14.0pt;-->
      <td colspan="1" style='border-bottom:none;'>2. PROGRAM</td>
      <td colspan="3" style='border-bottom:none'>3. AGENCY CODE </td>
      <td colspan="4" style='border-bottom:none;border-right:none;'>4. NAME &amp; ADDRESS OF STATE AGENCY</td>
      <td colspan="2" style='border-bottom:none;border-right:none;'>5. REPORTING YEAR</td>
    </tr>    
    
    <tr style='mso-height-source:userset;height:11.976pt;'>
      <td colspan="1" rowspan = "4" style='border-left:none;border-top:none;border-bottom:none;text-align:left;vertical-align:bottom;font-weight:bold;'>        <!--This td had width , width:14.0pt;-->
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
      <!--RChandrawat: This change is made to make School year dynamic, as per BA request. School year = (Fiscal Year-1) - FiscalYear. i.e. for FiscalYear 2014, school year should be 2013-2014-->
      <!--<td colspan="4" rowspan = "4" style='border-top:none;border-bottom:none;border-right:none;vertical-align:bottom;font-weight:bold;'>
        School Year 2014-2015
      </td>-->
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
    <tr style='mso-height-source:userset;height:0.1pt;'>
        <td colspan="11" style='border-bottom:none;border-top:none'></td>
    </tr>

    <tr style='mso-height-source:userset;height:92.00pt;'> <!--old working row height: 91.816-->     
    <!--<td colspan="1" style='text-align:left;border-bottom:none;mso-pattern:auto none;'>      
    </td>-->
     
      <td colspan="1" style='vertical-align:middle;text-align:center;border-bottom:none;font-weight:bold;'>
        State ID
      </td>
      <td colspan="1" style='vertical-align:middle;text-align:center;border-bottom:none;font-weight:bold;'>
        SFA ID 
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        Type of SFA:  Public
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        Type of SFA: Private
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        School Year From
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        School Year To
      </td>
      <td colspan="1" style='vertical-align:middle;text-align:center;border-bottom:none;font-weight:bold;'>
        SFA Name
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        SFA City
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        SFA Zip Code
      </td>
      <!--<td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        Type of SFA:  Public
      </td>-->
      <!--<td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        Type of SFA: Private
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        School Year From
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        School Year To
      </td>-->
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        1-1. Total Schools
        (Do not include RCCIs)
        A. Number of Schools OR Institutions
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        1-1. Total Schools
        (Do not include RCCIs)
        B. Number of Students
      </td>

      
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          1-2. Total RCCIs
          (Do not include schools counted in 1-1)
          A. Number of Schools OR Institutions
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          1-2. Total RCCIs
          (Do not include schools counted in 1-1)
          B. Number of Students
        </td>       
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          1-2a. RCCIs with day students (Report ONLY day students in 1-2aB)
          A. Number of Schools OR Institutions
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          1-2a. RCCIs with day students (Report ONLY day students in 1-2aB)
          B. Number of Students
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          1-2b. RCCIs with NO day students
          A. Number of Schools OR Institutions
        </td>      
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          1-2b. RCCIs with NO day students
          B. Number of Students
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          2-1. Operating Provision 2/3 in a BASE year for NSLP and SBP
          A. Number of Schools AND Institutions
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          2-1. Operating Provision 2/3 in a BASE year for NSLP and SBP
          B. Number of Students
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          2-2. Operating Provision 2/3 in a NON BASE year for NSLP and SBP
          A. Number of Schools AND Institutions
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          2-2. Operating Provision 2/3 in a NON BASE year for NSLP and SBP
          B. Number of Students
        </td>
        <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
          2-2a. Provision 2/3 students reported as FREE in a NON BASE year
          B. Number of Students
        </td>

       <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
         2-2b. Provision 2/3 students reported as REDUCED PRICE in a NON BASE year
         B. Number of Students
       </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        2-3. Operating the Community Eligibility Option
        A. Number of Schools AND Institutions
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        2-3. Operating the Community Eligibility Option
        B. Number of Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        2-4. Operating other alternatives for NSLP and SBP
        A. Number of Schools AND Institutions
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        2-4. Operating other alternatives for NSLP and SBP
        B. Number of Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        2-5. Operating an alternate provision(s) for only SBP or only NSLP
        A. Number of Schools AND Institutions
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        2-5. Operating an alternate provision(s) for only SBP or only NSLP
        B. Number of Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        3-1. Enter a "1" only if all schools and/or RCCIs in the SFA were not required to perform direct certification with SNAP (i.e. NON BASE year Provision 2/3 for all schools), otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        3-2. Students directly certified through Supplemental Nutrition Assistance Program (SNAP): Do not include students certified with SNAP through the letter method
        B. Number of FREE Students
      </td>
      

      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        3-3. Students directly certified through other programs: Include those directly certified through Temporary Assistance for Needy Families (TANF), Food Distribution Program on Indian Reservations (FDPIR), or Medicaid (if applicable); those documented as homeless, migrant, runaway, foster, Head Start, Pre-K Even Start, or non-applicant but approved by local officials. DO NOT include SNAP students already reported in 3-2
        B. Number of FREE Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        3-4. Students certified categorically FREE eligible through SNAP letter method: Include students certified for free meals through the family providing a letter from the SNAP agency
        B. Number of FREE Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        4-1. Approved as categorically FREE Eligible: Based on those providing documentation (e.g. a case number for SNAP, TANF, FDPIR on an application)
        A. Number of Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        4-1. Approved as categorically FREE Eligible: Based on those providing documentation (e.g. a case number for SNAP, TANF, FDPIR on an application)
        B. Number of Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        4-2. Approved as FREE eligible: Based on household size and income information
        A. Number of Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        4-2. Approved as FREE eligible: Based on household size and income information
        B. Number of Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        4-3. Approved as REDUCED PRICE eligible: Based on household size and income information
        A. Number of Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        4-3. Approved as REDUCED PRICE eligible: Based on household size and income information
        B. Number of Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        T-1. Total FREE Eligible Students Reported
        (3-2B) + (3-3B) + (3-4B) + (4-1B) + (4-2B) + (2-2aB, if applicable)
      </td>

      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        T-2. Total REDUCED PRICE Eligible Students Reported
        (4-3B) + (2-2bB, if applicable)
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-1. Enter a "1", if ALL schools and/or RCCIs are exempt from verification, otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-2. Was verification performed and completed?

        Enter a "1" if Yes, completed by November 15th, otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-2. Was verification performed and completed?

        Enter a "1", if Yes completed after November 15th, otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-2. Was verification performed and completed?

        Enter a "1", if No, verification was NOT performed or the process was not completed, otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-3. Type of Verification process used:

        1. Enter a "1", if Standard (Lesser of 3% or 3,000 error-prone), otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-3. Type of Verification process used:

        2. Enter a "1", if Alternate one (Lesser of 3% or 3,000 selected randomly), otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-3. Type of Verification process used:

        3. Enter a "1", if Alternate two (Lesser of 1% or 1,000 error prone applications PLUS lesser of one-half of one percent or 500 applications with SNAP/TANF/FDPIR case numbers), otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-4. Total ERROR PRONE applications: Report all applications as of October 1st considered error prone
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-5. Number of applications selected for verification sample
      </td>

      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-6.  Enter a "1", if direct verification was not conducted in the SFA, (i.e. not one of the schools and/or RCCIs in the SFA performed direct verification), otherwise enter a "0"
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-7. Confirmed through direct verification
        A. Number of Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-7. Confirmed through direct verification
        B. Number of Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        1. Responded, NO CHANGE
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        1. Responded, NO CHANGE
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        2. Responded, Changed to REDUCED PRICE
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        2. Responded, Changed to REDUCED PRICE
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        3. Responded, Changed to PAID
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        3. Responded, Changed to PAID
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        4. NOT Responded, Changed to PAID
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        A. FREE-Categorically Eligible
        4. NOT Responded, Changed to PAID
        b. Students
      </td>

      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        1. Responded, NO CHANGE
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        1. Responded, NO CHANGE
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        2. Responded, Changed to REDUCED PRICE
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        2. Responded, Changed to REDUCED PRICE
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        3. Responded, Changed to PAID
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        3. Responded, Changed to PAID
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        4. NOT Responded, Changed to PAID
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        B. FREE-Income
        4. NOT Responded, Changed to PAID
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        1. Responded, NO CHANGE
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        1. Responded, NO CHANGE
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        2. Responded, Changed to FREE
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        2. Responded, Changed to FREE
        b. Students
      </td>

      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        3. Responded, Changed to PAID
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        3. Responded, Changed to PAID
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        4. NOT Responded, Changed to PAID
        a. Applications
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        5-8. Results of Verification by Original Benefit Type
        C. REDUCED PRICE-Income
        4. NOT Responded, Changed to PAID
        b. Students
      </td>
      <td colspan="1" style='vertical-align:middle;border-bottom:none;font-weight:bold;'>
        VC-1.  Total questionable applications verified for cause (Enter "N/A" if not applicable)
      </td>      
    
    </tr>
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
          <!--<td colspan="1" style='text-align:left;vertical-align:bottom;'>
            <xsl:value-of select="@SortOrder" />
          </td>-->
        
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
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=8]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=9]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=10]/@TextValue" />
        </td>
        <!--<td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" />
        </td>-->
        <!--<td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" />
        </td>-->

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
          <!--RChandrawat:this td used to have a number formatting property 'mso-number-format:"\@";', just like SFA id td (columnOrder3), I removed this to display this column value as numbers, and NOT string-->
          <xsl:value-of select="format-number(Column[@ColumnOrder=14]/@TextValue,'0')" />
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
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=43]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=44]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=45]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=46]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=47]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=48]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=49]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=50]/@TextValue" />
        </td>

        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=51]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=52]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=53]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=54]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=55]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=56]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=57]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=58]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=59]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=60]/@TextValue" />
        </td>

        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=61]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=62]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=63]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=64]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=65]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=66]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=67]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=68]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=69]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=70]/@TextValue" />
        </td>

        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=71]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=72]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=73]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=74]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=75]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=76]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=77]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=78]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=79]/@TextValue" />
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
      <!--CR 30336 Release 6.18 : RChandrawat on 2016/06/29-->
      <td colspan="3" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-742 (10-12) Aggregated SFA Data </td>
      <td colspan="5" style='font-size:6pt;border: 2pt solid;border-left:none;border-bottom:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
      <td colspan="1"  style='font-size:6pt;border: 2pt solid;text-align:right;border-left:none;border-bottom:none;border-right:none;'></td>
    </tr>
    
    <tr style='mso-height-source:userset;height:10.179pt;'>
      <td colspan="2" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>NDB Electronic Version</td>
      <td colspan="6" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
      <td colspan="2" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-top:none;border-right:none;'>       
        <!--Page <xsl:value-of select="$currPageNumber" />  of <xsl:value-of select="$totalPage" />-->
      </td>
      <td colspan="1" style='border-left:none;border-bottom:none;border-top:none;border-right:none;'></td>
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
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3']/Column[@ColumnOrder='3']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>
  
  <!-- Template for Totals-->
  <xsl:template name="printTotals">
    <tr style='mso-height-source:userset;height:15.0pt;'>
      <!--<td colspan="1" style='vertical-align:bottom;text-align:right;border-bottom:none;mso-pattern:auto none;'></td>-->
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
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='37']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='38']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='39']/@Value"/>
        </span>
      </td>

      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='40']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='41']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='42']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='43']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='44']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='45']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='46']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='47']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='48']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='49']/@Value"/>
        </span>
      </td>

      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='50']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='51']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='52']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='53']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='54']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='55']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='56']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='57']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='58']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='59']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='60']/@Value"/>
        </span>
      </td>

      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='61']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='62']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='63']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='64']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='65']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='66']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='67']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='68']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='69']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='70']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='71']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='72']/@Value"/>
        </span>
      </td>

      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='73']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='74']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='75']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='76']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='77']/@Value"/>
        </span>
      </td>
      <td colspan="1" style='vertical-align:bottom;text-align:right;'>
        <span style=''>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='78']/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>


  <xsl:template name="displayRawData">
      
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
       <tr style='mso-height-source:userset;height:17.964pt;'>
        <!--<td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="@SortOrder" />
        </td>-->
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
         <td colspan="1" style='text-align:right;vertical-align:bottom;'>
           <xsl:value-of select="Column[@ColumnOrder=7]/@TextValue" />
         </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=8]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=9]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:left;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=10]/@TextValue" />
        </td>
        <!--<td colspan="1" style='text-align:right;vertical-align:bottom;'>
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
        </td>-->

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
          <!--RChandrawat:this td used to have a number formatting property 'mso-number-format:"\@";', just like SFA id td (columnOrder3), I removed this to display this column value as numbers, and NOT string-->
          <xsl:value-of select="format-number(Column[@ColumnOrder=14]/@TextValue,'0')" />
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
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=43]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=44]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=45]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=46]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=47]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=48]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=49]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=50]/@TextValue" />
        </td>

        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=51]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=52]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=53]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=54]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=55]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=56]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=57]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=58]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=59]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=60]/@TextValue" />
        </td>

        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=61]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=62]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=63]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=64]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=65]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=66]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=67]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=68]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=69]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=70]/@TextValue" />
        </td>

        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=71]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=72]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=73]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=74]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=75]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=76]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=77]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=78]/@TextValue" />
        </td>
        <td colspan="1" style='text-align:right;vertical-align:bottom;'>
          <xsl:value-of select="Column[@ColumnOrder=79]/@TextValue" />
        </td>
      </tr>
    </xsl:for-each>
  </xsl:template>
    
</xsl:stylesheet>