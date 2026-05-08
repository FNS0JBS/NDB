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
  
  <xsl:variable name="HtmlPage1Rows">7</xsl:variable>  
  <xsl:variable name="HtmlPage2Rows">20</xsl:variable>
  <xsl:variable name="HtmlPage1HeaderRows">17</xsl:variable>
  <xsl:variable name="HtmlPage2HeaderRows">2</xsl:variable>
  <xsl:variable name="totalPage">
    <xsl:choose>
      <xsl:when test="$totalRow &gt; $HtmlPage1Rows">
        <xsl:value-of select="ceiling(($totalRow - $HtmlPage1Rows - 1) div $HtmlPage2Rows) + 1" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="1" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>

  <xsl:variable name="Footer1Rows">2</xsl:variable>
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
        <xsl:value-of select="$HtmlPage1HeaderRows + $HtmlPage1Rows + $Footer2Rows" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="  ( $HtmlPage1HeaderRows + $HtmlPage1Rows + $Footer2Rows) + ($HtmlPage2HeaderRows + $HtmlPage2Rows  +$Footer2Rows) * ($currPageNumber - 1) " />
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
                <!-- Remove pagination 
                <xsl:call-template name="ExcelPageBreaks">
                  <xsl:with-param name="currPageNumber" select="1" />
                </xsl:call-template>
                -->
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
            <col style="mso-width-source:userset;width:158pt"/>     
            <col style="mso-width-source:userset;width:158pt"/>
            <col style="mso-width-source:userset;width:158pt"/> 
            <col style="mso-width-source:userset;width:158pt"/>
            <col style="mso-width-source:userset;width:158pt"/>
                        
            <xsl:call-template name="pageheader" />
            <xsl:call-template name="printRow" />
            
            <xsl:call-template name="footer1" />
            
            <!-- not required
            <tr style="page-break‐after: always" >
              <td colspan="5">                    
              </td>
            </tr>
            <xsl:call-template name="columnHeader" />                    
            <xsl:call-template name="displayRawData"/>
            -->
        </table>
      </body>
    </html>
  </xsl:template>

  <xsl:template name="pageheader">

    <tr style='mso-height-source:userset;height:10.1pt;'>
      <td colspan="5" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:10.1pt;'>  
      <td colspan="5" style='vertical-align:top;text-align:right;font-size:8pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:14.1pt;'>
      <td colspan="5" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">UNITED STATES DEPARTMENT OF AGRICULTURE - Food and Nutrition Service</div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:17.1pt;font-weight:bold;'> 
      <td colspan="5" style='font-size:12pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">SCHOOL FOOD AUTHORITY PAID LUNCH PRICE REPORT</div>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:17.1pt;'>
      <td colspan="5" style='font-size:10pt;border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">This form is for reporting SFA <span style="font-weight:bold;">paid</span> reimbursable lunch price data by each group of students.</div>
      </td>
    </tr>

    <tr style='mso-height-source:auto;height:18pt;'>
      <td colspan="1" style='font-size:10pt; text-align:left; font-weight:bold; background:silver;mso-pattern:auto none; border:black;'>
        STATE AGENCY NAME:
      </td>
      <td colspan="1" style='font-size:8pt; text-align:left; border:black;'>
        <xsl:value-of select="/Submissions/Submission/Geographic[@Level='Agency']/Agency/@Name"/>
      </td>
      <td colspan="2" style='font-size:10pt; text-align:left; background:silver;mso-pattern:auto none; border:black;'>
        Enter the <span style='font-weight:bold;'>State Agency</span> total number of SFAs:
      </td>
      <td colspan="1" style='font-size:10pt; text-align:left; border:black;'>
        <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2']/Column[@ColumnOrder='2']/@Value"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:18pt;'>
      <td colspan="2" style='font-size:10pt; border-left:none;border-right:none;border-bottom:none;border-top:none;'></td>
      <td colspan="2" style='font-size:10pt; text-align:left;background:silver;mso-pattern:auto none; border:black;'>Enter the school year (20XX-20XX):</td>
      <td colspan="1" style='font-size:10pt; text-align:left; border:black;'>
        <xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear -1"/>-<xsl:value-of select="/Submissions/Submission/Time[@Level='Month']/ForCYMonth/@FiscalYear"/>
      </td>
    </tr>
    
    <tr style='mso-height-source:userset;height:15pt;'>
    </tr>
    
    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="5" style='font-size:11pt; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">
          <span style="font-weight:bold;">Instructions:</span> Please enter the most frequently charged price for each group of students. Students should be
        </div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="5" style='font-size:11pt; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">
          grouped into the <span style="font-weight:bold;">Elementary, Middle/Junior High,</span> and <span style="font-weight:bold;">High</span> school categories as used within each SFA.
        </div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="5" style='font-size:11pt; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">
          *For SFAs with no students in one of the above groups, please enter "N/A".
        </div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:15pt;'>
      <td colspan="5" style='font-size:11pt; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">
          **For SFAs that do not charge a paid price for student lunches please enter "$0.00".
        </div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:33pt;'>
      <td colspan="5" style='font-size:11pt; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="center">
          ***State agencies must consolidate paid lunch prices reported by SFAs for the current school year and submit the FNS-828 to FNS by the last operating day of January each year.
        </div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:63pt;'>
      <td colspan="5" style='font-size:8pt; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <div align="left">
          <!--Public reporting burden for this collection of information is estimated to average 10 hours per response, including the time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and completing and reviewing the collection of information. An agency may not conduct or sponsor, and a person is not required to respond to, a collection of information unless it displays a currently valid OMB control number.  Send comments regarding this burden estimate or any other aspect of this collection of information, including suggestions for reducing this burden, to: U.S. Department of Agriculture, Food and Nutrition Services, Office of Research and Analysis, 3101 Park Center Drive, Room 1014, Alexandria, VA 22302 ATTN: PRA (0584-xxxx*). Do not return the completed form to this addres-->s.
      According to the Paperwork Reduction Act of 1995, an agency may not conduct or sponsor, and a person is not required to respond to, a collection of information unless it displays a valid OMB control number. The valid OMB control number for this information collection is 0584-0594. The time required to complete this information collection is estimated to average 10 hours per response, including the time for reviewing instructions, searching existing data sources, gathering and maintaining the data needed, and completing and reviewing the collection of information.  
      </div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:17.1pt;'>
      <td colspan='1' style='font-size:12pt; text-align:center; border:black;'>Column 1</td>
      <td colspan='1' style='font-size:12pt; text-align:center; border:black;'>Column 2</td>
      <td colspan='1' style='font-size:12pt; text-align:center; border:black;'>Column 3</td>
      <td colspan='1' style='font-size:12pt; text-align:center; border:black;'>Column 4</td>
      <td colspan='1' style='font-size:12pt; text-align:center; border:black;'>Column 5</td>
    </tr>

    <tr style='mso-height-source:userset;height:32.1pt;'>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>SFA ID</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>SFA Name</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>Elementary</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>Middle/Junior High</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>High</td>
    </tr>

    <tr style='mso-height-source:userset;height:67.5pt;'>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'></td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; font-style:italic; border:black;'>
        Enter the name of the SFA
      </td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; font-style:italic; border:black;'>
        Enter the most frequently charged paid lunch price for elementary school students ($X.XX).
      </td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; font-style:italic; border:black;'>
        Enter the most frequently charged paid lunch price for middle/jr high school students ($X.XX).
      </td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; font-style:italic; border:black;'>
        Enter the most frequently charged paid lunch price for high school students ($X.XX).
      </td>
    </tr>


  </xsl:template>

  <xsl:template name="columnHeader">
    <tr style='mso-height-source:userset;height:0.3pt;'>
      <td colspan='5' style='border:none;'></td>
    </tr>
    <tr style='mso-height-source:userset;height:32.1pt;'>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>SFA ID</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>SFA Name</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>Elementary</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>Middle/Junior High</td>
      <td colspan='1' style='font-size:10pt; text-align:center; vertical-align:middle; background:silver;mso-pattern:auto none; border:black;'>High</td>
    </tr>
  </xsl:template>
    
  <xsl:template name="printRow">    
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">

      <!-- Remove pagination 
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
        <xsl:call-template name="columnHeader" />
      </xsl:if>
      -->

      <tr style='mso-height-source:userset; height:27.8pt;'>
        <td colspan="1" style='font-size:10pt;text-align:left;vertical-align:top; border:black; mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=2]/@TextValue" />
        </td>
        <td colspan="1" style='font-size:10pt;text-align:left;vertical-align:top; border:black; mso-number-format:"\@";'>
          <xsl:value-of select="Column[@ColumnOrder=3]/@TextValue" />
        </td>
        <td colspan="1" style='font-size:10pt;text-align:center;vertical-align:middle; border:black; mso-number-format:"\0022$\0022\#\,\#\#0\.00";'>
          <xsl:value-of select="Column[@ColumnOrder=4]/@TextValue" />
        </td>
        <td colspan="1" style='font-size:10pt;text-align:center;vertical-align:middle; border:black; mso-number-format:"\0022$\0022\#\,\#\#0\.00";'>
          <xsl:value-of select="Column[@ColumnOrder=5]/@TextValue" />
        </td>
        <td colspan="1" style='font-size:10pt;text-align:center;vertical-align:middle; border:black; mso-number-format:"\0022$\0022\#\,\#\#0\.00";'>
          <xsl:value-of select="Column[@ColumnOrder=6]/@TextValue" />
        </td>

      </tr>

      <!-- Remove pagination 
      <xsl:if test="(position() - $HtmlPage1Rows) mod $HtmlPage2Rows = 0 and position() != ($totalRow - 1)">
        <xsl:call-template name="footer2">
          <xsl:with-param name="currPageNumber" select="$currPageNumber" />
        </xsl:call-template>
        <xsl:call-template name="pagebreak"/>
      </xsl:if>
      -->

    </xsl:for-each>
  </xsl:template>

  <xsl:template name="footer1">
    <tr style='mso-height-source:userset;height:27.9pt;'>
      <td colspan="2" style='font-size:8pt; text-align:left; vertical-align:bottom; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        FORM FNS-828 (05-11) Aggregated SFA Data <!--CR 30336 Release 6.18 : RChandrawat on 2016/07/22-->
      </td>
      <td colspan="1" style='font-size:20pt; text-align:center; vertical-align:bottom; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        SBU
      </td>
      <td colspan="2" style='font-size:8pt; text-align:left; vertical-align:bottom; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:13.1pt;'>
      <td colspan="5" style='font-size:8pt; text-align:left; vertical-align:bottom; border-left:none;border-right:none;border-bottom:none;border-top:none;'>
        <!--Electronic Form Version Designed in Adobe 9.1 Version-->
        <!--CR 30336 Release 6.18 : RChandrawat on 2016/07/22-->
      </td>
    </tr>

  </xsl:template>

  <xsl:template name="footer2">
    <xsl:param name="currPageNumber" />
    
    <tr style='mso-height-source:userset;height:10.179pt;'>
      <td colspan="3" style='font-size:6pt;text-align:left;border-left:none;border-bottom:none;border-right:none;border-top:none;'>
        FORM FNS-828 (05-11) Aggregated SFA Data <!--CR 30336 Release 6.18 : RChandrawat on 2016/07/22-->
      </td>
      <td colspan="2" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;border-top:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
    </tr>
    
    <tr style='mso-height-source:userset;height:10.179pt;'>
      <td colspan="2" style='font-size:6pt;text-align:left;border-left:none;border-bottom:none;border-right:none;border-top:none;'>
        NDB Electronic Version
      </td>
      <td colspan="3" style='font-size:6pt;text-align:right;border-left:none;border-bottom:none;border-right:none;border-top:none;'>       
        Page <xsl:value-of select="$currPageNumber" />  of <xsl:value-of select="$totalPage" />
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="pagebreak">
    <PageBreaks />     
  </xsl:template>

  <xsl:template name="displayRawData">
      
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@RowNumber=1]">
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
    </xsl:for-each>
  </xsl:template>
    
</xsl:stylesheet>