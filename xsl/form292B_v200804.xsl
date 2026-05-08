<?xml version="1.0"?>
<!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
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

  <xsl:variable name="item11Length">
    <xsl:value-of select="17" />
  </xsl:variable>

  <xsl:variable name="totalNumberProjectArea1">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=1 and @RowNumber=11])" />
  </xsl:variable>
  <xsl:variable name="totalNumberProjectArea2">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=2 and @RowNumber=11])" />
  </xsl:variable>
  <xsl:variable name="totalNumberProjectArea3">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=3 and @RowNumber=11])" />
  </xsl:variable>
  <xsl:variable name="totalNumberProjectArea4">
    <xsl:value-of select="count(Submissions/Submission/SubmissionData/Row[@PageNumber=4 and @RowNumber=11])" />
  </xsl:variable>

  <xsl:variable name="startSortOrder1">
    <xsl:value-of select="1" />
  </xsl:variable>
  <xsl:variable name="startSortOrder2">
    <xsl:value-of select="$totalNumberProjectArea1+1" />
  </xsl:variable>
  <xsl:variable name="startSortOrder3">
    <xsl:value-of select="$totalNumberProjectArea1+$totalNumberProjectArea2+1" />
  </xsl:variable>
  <xsl:variable name="startSortOrder4">
    <xsl:value-of select="$totalNumberProjectArea1+$totalNumberProjectArea2+$totalNumberProjectArea3+1" />
  </xsl:variable>

  <xsl:variable name="emptyRow1">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea1 &gt; $item11Length -1" >
        <xsl:value-of select="0" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$item11Length - ($totalNumberProjectArea1 mod $item11Length)" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  <xsl:variable name="emptyRow2">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea2 &gt; $item11Length -1" >
        <xsl:value-of select="0" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$item11Length - ($totalNumberProjectArea2 mod $item11Length)" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  <xsl:variable name="emptyRow3">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea3 &gt; $item11Length -1" >
        <xsl:value-of select="0" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$item11Length - ($totalNumberProjectArea3 mod $item11Length)" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>
  <xsl:variable name="emptyRow4">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea4 &gt; $item11Length -1" >
        <xsl:value-of select="0" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$item11Length - ($totalNumberProjectArea4 mod $item11Length)" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <xsl:variable name="defaultRowPerPage">
    <xsl:value-of select="40" />
  </xsl:variable>
  
  <xsl:variable name="pagebreakRow1">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea1 &gt; $item11Length" >
        <xsl:value-of select="$totalNumberProjectArea1 - $item11Length + $defaultRowPerPage" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$defaultRowPerPage" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>

  <xsl:variable name="pagebreakRow2">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea2 &gt; $item11Length" >
        <xsl:value-of select="$pagebreakRow1 + $totalNumberProjectArea2 - $item11Length + $defaultRowPerPage" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$pagebreakRow1 + $defaultRowPerPage" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>

  <xsl:variable name="pagebreakRow3">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea3 &gt; $item11Length" >
        <xsl:value-of select="$pagebreakRow2 + $totalNumberProjectArea3 - $item11Length + $defaultRowPerPage" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$pagebreakRow2 + $defaultRowPerPage" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>

  <xsl:variable name="pagebreakRow4">
    <xsl:choose>
      <xsl:when test="$totalNumberProjectArea4 &gt; $item11Length" >
        <xsl:value-of select="$pagebreakRow3 + $totalNumberProjectArea4 - $item11Length + $defaultRowPerPage" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:value-of select="$pagebreakRow3 + $defaultRowPerPage" />
      </xsl:otherwise>
    </xsl:choose>
  </xsl:variable>

  <xsl:template name="addComma">
    <xsl:param name="inputString" />
    <xsl:if test="$inputString != ''">
      <xsl:value-of select="concat($inputString,',')"></xsl:value-of>
    </xsl:if>
  </xsl:template>

  <xsl:variable name="item10New1Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>

  <xsl:variable name="item10New2Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>

  <xsl:variable name="item10New3Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>

  <xsl:variable name="item10New4Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>
  
  <xsl:variable name="item10New1">
    <xsl:value-of select="substring($item10New1Original,1,string-length($item10New1Original)-1)"/>
  </xsl:variable>

  <xsl:variable name="item10New2">
    <xsl:value-of select="substring($item10New2Original,1,string-length($item10New2Original)-1)"/>
  </xsl:variable>

  <xsl:variable name="item10New3">
    <xsl:value-of select="substring($item10New3Original,1,string-length($item10New3Original)-1)"/>
  </xsl:variable>

  <xsl:variable name="item10New4">
    <xsl:value-of select="substring($item10New4Original,1,string-length($item10New4Original)-1)"/>
  </xsl:variable>

  <xsl:variable name="item10Ongoing1Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>

  <xsl:variable name="item10Ongoing2Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>

  <xsl:variable name="item10Ongoing3Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>

  <xsl:variable name="item10Ongoing4Original">
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder='2']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder='3']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder='4']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder='5']/@TextValue"/>
    </xsl:call-template>
    <xsl:call-template name="addComma">
      <xsl:with-param name="inputString" select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder='6']/@TextValue"/>
    </xsl:call-template>
  </xsl:variable>

  <xsl:variable name="item10Ongoing1">
    <xsl:value-of select="substring($item10Ongoing1Original,1,string-length($item10Ongoing1Original)-1)"/>
  </xsl:variable>

  <xsl:variable name="item10Ongoing2">
    <xsl:value-of select="substring($item10Ongoing2Original,1,string-length($item10Ongoing2Original)-1)"/>
  </xsl:variable>

  <xsl:variable name="item10Ongoing3">
    <xsl:value-of select="substring($item10Ongoing3Original,1,string-length($item10Ongoing3Original)-1)"/>
  </xsl:variable>

  <xsl:variable name="item10Ongoing4">
    <xsl:value-of select="substring($item10Ongoing4Original,1,string-length($item10Ongoing4Original)-1)"/>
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
	{mso-header-data:"&amp;R &amp;\0022 Arial\,Bold\0022 &amp;6 FORM APPROVED OMB NO. 0584-0037 &#160;&#160;&#160;&#160;";
	mso-footer-data:"&amp;R &amp;\0022 Arial\,Regular\0022 &amp;6 Page &amp;P of &amp;N &#160;&#160;&#160;&#160;&#160;&#160;";
	margin:.35in .0in .35in .0in;
	mso-horizontal-page-align:center;
	mso-header-margin:.20in;
	mso-footer-margin:.25in;
	mso-page-orientation:portrait;}
table
	{
	mso-displayed-decimal-separator:"\.";
	mso-displayed-thousand-separator:"\,";
	padding:2pt;
	border-collapse: collapse;
	table-layout:fixed;
	<!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--width:564pt-->
  width:590pt
}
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
        &lt;x:Scale>82&lt;/x:Scale>
       &lt;x:HorizontalResolution>600&lt;/x:HorizontalResolution>
       &lt;x:VerticalResolution>600&lt;/x:VerticalResolution>
      &lt;/x:Print>
      &lt;x:Selected/>
      &lt;x:DoNotDisplayGridlines/>
     &lt;/x:WorksheetOptions>
       &lt;x:PageBreaks>
     &lt;x:RowBreaks>
</xsl:text>

      <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
      <xsl:text disable-output-escaping="yes">
        &lt;x:RowBreak>
          &lt;x:Row>
      </xsl:text>
        <xsl:value-of select="$pagebreakRow1" />
      <xsl:text disable-output-escaping="yes">
        &lt;/x:Row>
        &lt;/x:RowBreak>
      </xsl:text>

      <xsl:text disable-output-escaping="yes">
        &lt;x:RowBreak>
          &lt;x:Row>
      </xsl:text>
        <xsl:value-of select="$pagebreakRow2" />
      <xsl:text disable-output-escaping="yes">
        &lt;/x:Row>
        &lt;/x:RowBreak>
      </xsl:text>

      <xsl:text disable-output-escaping="yes">
        &lt;x:RowBreak>
          &lt;x:Row>
      </xsl:text>
        <xsl:value-of select="$pagebreakRow3" />
      <xsl:text disable-output-escaping="yes">
        &lt;/x:Row>
        &lt;/x:RowBreak>
      </xsl:text>

      <xsl:text disable-output-escaping="yes">
        &lt;x:RowBreak>
          &lt;x:Row>
      </xsl:text>
        <xsl:value-of select="$pagebreakRow4" />
      <xsl:text disable-output-escaping="yes">
        &lt;/x:Row>
        &lt;/x:RowBreak>
      </xsl:text>

<xsl:text disable-output-escaping="yes">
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
          <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
          <!--<col style="mso-width-source:userset;width:57pt"/>
          <col style="mso-width-source:userset;width:24pt"/>
          <col style="mso-width-source:userset;width:84pt"/>
          <col style="mso-width-source:userset;width:21pt"/>
          <col style="mso-width-source:userset;width:27pt"/>
          <col style="mso-width-source:userset;width:27pt"/>
          <col style="mso-width-source:userset;width:21pt"/>
          <col style="mso-width-source:userset;width:51pt"/>
          <col style="mso-width-source:userset;width:9pt"/>
          <col style="mso-width-source:userset;width:42pt"/>
          <col style="mso-width-source:userset;width:51pt"/>
          <col style="mso-width-source:userset;width:48pt"/>
          <col style="mso-width-source:userset;width:27pt"/>
          <col style="mso-width-source:userset;width:21pt"/>
          <col style="mso-width-source:userset;width:54pt"/>-->
          
          <col style="mso-width-source:userset;width:57pt"/>
          <col style="mso-width-source:userset;width:24pt"/>
          <col style="mso-width-source:userset;width:84pt"/>
          <col style="mso-width-source:userset;width:21pt"/>
          <col style="mso-width-source:userset;width:27pt"/>
          <col style="mso-width-source:userset;width:27pt"/>
          <col style="mso-width-source:userset;width:21pt"/>
          <col style="mso-width-source:userset;width:58pt"/>
          <col style="mso-width-source:userset;width:9pt"/>
          <col style="mso-width-source:userset;width:42pt"/>
          <col style="mso-width-source:userset;width:51pt"/>
          <col style="mso-width-source:userset;width:48pt"/>
          <col style="mso-width-source:userset;width:38pt"/>
          <col style="mso-width-source:userset;width:21pt"/>
          <col style="mso-width-source:userset;width:62pt"/>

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

          <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
          <!--<xsl:if test="($totalNumberProjectArea1 &gt; $item11Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='1178']/Column[@ColumnOrder='3']/@Value = 1)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='13115']/Column[@ColumnOrder='2']/@Value = 2)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='13118']/Column[@ColumnOrder='2']/@Value = 2)
	">
            <xsl:call-template name="printAttachment1"/>
          </xsl:if>-->
          
          <!--<xsl:if test="(Submissions/Submission/SubmissionData/Row[@RowOrder='212']/Column[@ColumnOrder = 1]/@Value = 1) and
	(($totalNumberProjectArea2 &gt; $item11Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='2178']/Column[@ColumnOrder='3']/@Value = 1)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='23115']/Column[@ColumnOrder='2']/@Value = 2)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='23118']/Column[@ColumnOrder='2']/@Value = 2))
	">
            <xsl:call-template name="printAttachment2"/>
          </xsl:if>

          <xsl:if test="(Submissions/Submission/SubmissionData/Row[@RowOrder='312']/Column[@ColumnOrder = 1]/@Value = 1) and
	(($totalNumberProjectArea3 &gt; $item11Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='3178']/Column[@ColumnOrder='3']/@Value = 1)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='33115']/Column[@ColumnOrder='2']/@Value = 2)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='33118']/Column[@ColumnOrder='2']/@Value = 2))
	">
            <xsl:call-template name="printAttachment3"/>
          </xsl:if>

          <xsl:if test="(Submissions/Submission/SubmissionData/Row[@RowOrder='412']/Column[@ColumnOrder = 1]/@Value = 1) and
	(($totalNumberProjectArea4 &gt; $item11Length)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='4178']/Column[@ColumnOrder='3']/@Value = 1)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='43115']/Column[@ColumnOrder='2']/@Value = 2)
	or (/Submissions/Submission/SubmissionData/Row[@RowOrder='43118']/Column[@ColumnOrder='2']/@Value = 2))
	">
            <xsl:call-template name="printAttachment4"/>
          </xsl:if>-->

        </table>

      </body>
    </html>

  </xsl:template>

  <xsl:template name="columnHeader11">

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>11. GIVE TOTAL BREAKDOWN OF DISASTER FOOD STAMP BENEFIT ISSUANCE FOR EACH PROJECT AREA AFFECTED</td>
    </tr>

    <tr style='mso-height-source:userset;height:48.0pt;'>
      <td colspan="3" style='border-bottom:none;background:silver;mso-pattern:auto none;'></td>
      <td colspan="7" style='border-bottom:none;vertical-align:middle;text-align:center;border-right: 1.0pt #606060;'>
        <b>
          NEW APPLICANT<br/>HOUSEHOLDS APPROVED
        </b>
      </td>
      <td colspan="4" style='border-bottom:none;vertical-align:middle;text-align:center;'>
        <b>
          ONGOING RECIPIENT<br/>HOUSEHOLDS APPROVED
        </b>
      </td>
      <td colspan="1" style='border:#606060 1pt;vertical-align:middle;font-size:7pt;'>
        <b>GRAND TOTAL OF BENEFITS ISSUED (1) + (2)</b>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:40.0pt;'>
      <td colspan="3" style='border-bottom:none;vertical-align:middle;text-align:center;font-size:6.3pt;'>NAME OF PROJECT AREA</td>
      <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:center;font-size:6.3pt;'>NUMBER OF HOUSEHOLDS ISSUED BENEFITS</td>
      <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:center;font-size:6.3pt;'>NUMBER OF PERSONS ISSUED BENEFITS</td>
      <td colspan="1" style='border-bottom:none;vertical-align:middle;text-align:center;font-size:6.3pt;'>TOTAL VALUE OF BENEFITS ISSUED (1)</td>
      <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:center;border-right: 1.0pt #606060;font-size:6.3pt;'>NUMBER OF HOUSEHOLDS DENIED</td>
      <td colspan="1" style='border-bottom:none;vertical-align:middle;text-align:center;font-size:6.3pt;'>NUMBER OF HOUSEHOLDS ISSUED SUPPLEMENTS</td>
      <td colspan="1" style='border-bottom:none;vertical-align:middle;text-align:center;font-size:6.3pt;'>NUMBER OF PERSONS ISSUED SUPPLEMENTS</td>
      <td colspan="2" style='border-bottom:none;vertical-align:middle;text-align:center;font-size:6.3pt;'>TOTAL VALUE OF SUPPLEMENTS ISSUED (2)</td>
      <td colspan="1" style='border-bottom:none;vertical-align:middle;text-align:center;background:silver;mso-pattern:auto none;font-size:6.3pt;'></td>
    </tr>

  </xsl:template>

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <xsl:template name="printRow11_1">

    <!--<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='1' and @RowNumber='11' and (@SortOrder &gt; 0) and (@SortOrder &lt; $startSortOrder1+$item11Length) ]">-->
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='1' and @RowNumber='11' and (@SortOrder &gt; 0)]">
      <xsl:sort select="@RowIdentifier"/>
      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

  </xsl:template>

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <xsl:template name="printRow11_2">

    <!--<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='2' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder2 -1) and (@SortOrder &lt; $startSortOrder2+$item11Length) ]">-->
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='2' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder2 -1)]">
      <xsl:sort select="@RowIdentifier"/>

      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

  </xsl:template>

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <xsl:template name="printRow11_3">

    <!--<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='3' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder3 -1) and (@SortOrder &lt; $startSortOrder3+$item11Length) ]">-->
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='3' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder3 -1) ]">
      <xsl:sort select="@RowIdentifier"/>

      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

  </xsl:template>

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <xsl:template name="printRow11_4">

    <!--<xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='4' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder4 -1) and (@SortOrder &lt; $startSortOrder4+$item11Length) ]">-->
    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='4' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder4 -1) ]">
    <xsl:sort select="@RowIdentifier"/>

      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

  </xsl:template>

  <xsl:template name="printEmptyRow">
    <xsl:param name="totalEmptyLength" />
    <xsl:if test="$totalEmptyLength &gt; 0">
      <tr style='mso-height-source:userset;'>
        <td colspan="3" style='border-bottom:none;vertical-align:middle;'></td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'></td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'></td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'></td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;border-right: 1.0pt #606060;'></td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'></td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'></td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'></td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'></td>
      </tr>
      <xsl:call-template name="printEmptyRow">
        <xsl:with-param name="totalEmptyLength" select="$totalEmptyLength - 1"/>
      </xsl:call-template>
    </xsl:if>
  </xsl:template>

  <xsl:template name="printTotal1">

    <tr style='mso-height-source:userset;'>
      <td colspan="3" style='border-top: 1pt;vertical-align:middle;text-align:center;'>
        <b>TOTALS</b>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 3]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 4]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 5]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;border-right: 1.0pt #606060;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 6]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 7]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 8]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 9]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        $
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='13623']/Column[@ColumnOrder = 10]/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="printTotal2">

    <tr style='mso-height-source:userset;'>
      <td colspan="3" style='border-top: 1pt;vertical-align:middle;text-align:center;'>
        <b>TOTALS</b>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 3]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 4]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 5]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;border-right: 1.0pt #606060;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 6]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 7]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 8]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 9]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        $
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='23623']/Column[@ColumnOrder = 10]/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="printTotal3">

    <tr style='mso-height-source:userset;'>
      <td colspan="3" style='border-top: 1pt;vertical-align:middle;text-align:center;'>
        <b>TOTALS</b>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 3]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 4]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 5]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;border-right: 1.0pt #606060;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 6]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 7]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 8]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 9]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        $
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='33623']/Column[@ColumnOrder = 10]/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="printTotal4">

    <tr style='mso-height-source:userset;'>
      <td colspan="3" style='border-top: 1pt;vertical-align:middle;text-align:center;'>
        <b>TOTALS</b>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 3]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 4]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 5]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;border-right: 1.0pt #606060;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 6]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 7]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 8]/@Value"/>
        </span>
      </td>
      <td colspan="2" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 9]/@Value"/>
        </span>
      </td>
      <td colspan="1" style='border-top: 1pt;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
        $
        <span style='font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='43623']/Column[@ColumnOrder = 10]/@Value"/>
        </span>
      </td>
    </tr>
  </xsl:template>

  <xsl:template name="printTotalEmpty">

    <tr style='mso-height-source:userset;'>
      <td colspan="3" style='border-bottom:none;border-top: 1pt;vertical-align:middle;text-align:center;'>
        <b>TOTALS</b>
      </td>
      <td colspan="2" style='border-bottom:none;border-top: 1pt;vertical-align:middle;'></td>
      <td colspan="2" style='border-bottom:none;border-top: 1pt;vertical-align:middle;'></td>
      <td colspan="1" style='border-bottom:none;border-top: 1pt;vertical-align:middle;'></td>
      <td colspan="2" style='border-bottom:none;border-top: 1pt;vertical-align:middle;border-right: 1.0pt #606060;'></td>
      <td colspan="1" style='border-bottom:none;border-top: 1pt;vertical-align:middle;'></td>
      <td colspan="1" style='border-bottom:none;border-top: 1pt;vertical-align:middle;'></td>
      <td colspan="2" style='border-bottom:none;border-top: 1pt;vertical-align:middle;'></td>
      <td colspan="1" style='border-bottom:none;border-top: 1pt;vertical-align:middle;'></td>
    </tr>
  </xsl:template>

  <xsl:template name="printBeforeItem1">

    <tr style='mso-height-source:userset;height:2pt;font-weight:bold;'>
      <td colspan="15" style='vertical-align:justify;font-size:6pt;border-top:none;border-left:none;border-right:none;'>
        <div align="right"></div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;'>
      <td colspan="4" style='border-right:none;border-bottom:none;border-top: 2pt solid;font-size:5pt;height:24.0pt;'>
        <b>U.S DEPARTMENT OF AGRICULTURE</b> - FOOD AND NUTRITION SERVICE
      </td>
      <td colspan="11" rowspan="2" style='border-top: 2pt solid;height:72.0pt;'>
        According to the Paperwork Reduction Act of 1995, no persons are required to respond to a collection of
        information unless it displays a valid OMB control number. The valid OMB control number for this
        information collection is 0584-0037. The time required to complete this information collection is
        estimated to average .42 hours per response, including the time for reviewing instructions, searching
        existing data sources, gathering and maintaining the data need, and completing reviewing the collection
        information.
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:48.0pt;'>
      <td colspan="4" style='border-right:none;border-top:none;border-bottom:none;font-size:10pt;vertical-align:middle;' align="center">
        <b>
          REPORT OF DISASTER FOOD <br/>STAMP BENEFIT ISSUANCE
        </b>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='height:36pt;'>
        Submit completed report to: Regional Administrator, Food and Nutrition Service, USDA no later than 45 days
        after completion of disaster relief operations.<br/>

        <b>DISASTER FOOD STAMP BENEFIT ISSUANCE. Complete items 1 through 15.</b> If the authentication to issue food
        stamp benefits under disaster procedures is extended, a separate report should be submitted for each
        authorization period.
      </td>
    </tr>

  </xsl:template>

  <xsl:template name="printFromItem13">
    <xsl:param name="disasterNumber" />

    <tr style='mso-height-source:userset;height:36.0pt;'>
      <td colspan="3" style='border-bottom:none'>13. SIGNATURE</td>
      <td colspan="11" style='border-bottom:none'>14. TITLE</td>
      <td colspan="1" style='border-bottom:none'>15. DATE</td>
    </tr>

    <tr style='mso-height-source:userset;height:36pt;'>
      <td colspan="3" style='border-bottom: 2pt solid;'>
        STAMP/CERTIFY DATE<br/>
        <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
          <xsl:value-of select="/Submissions/Submission/StampDate"/>
        </span>
      </td>
      <td colspan="8" style='border-bottom: 2pt solid;'>
        LAST UPDATED BY
        <br/><span style='text-align:left;font-weight:bold;'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateUser/@UserId"/>
        </span>
      </td>
      <td colspan="4" style='border-bottom: 2pt solid;'>
        LAST UPDATED ON
        <br/> <span style='mso-number-format:"mm\/dd\/yy";text-align:left;font-weight:bold;font-size:8.0pt'>
          <xsl:value-of select="/Submissions/Submission/LastUpdateDate"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:10.2pt;'>
      <td colspan="3" style='vertical-align:justify;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>FORM FNS-292-B (4-08) Previous Editions are Obsolete</td>
      <td colspan="7" style='font-size:7pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        This report is required by Regulations (7 CFR, Part 274).
      </td>
      <td colspan="5" style='text-align:right;vertical-align:justify;font-size:6pt;border-left:none;border-bottom:none;border-right:none;'>
        Printed on <xsl:value-of select="/Submissions/@GenerateDateTime"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:20.4pt;'>
      <td colspan="3" style='font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        NDB Electronic Version
      </td>
      <td colspan="7" style='font-size:7pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        The result of the emergency relief operations need to be comprehensive, accurate, and timely.
      </td>
      <td colspan="5" style='text-align:right;font-size:6pt;border-left:none;border-bottom:none;border-top:none;border-right:none;'>
        <!--
  Page <xsl:value-of select="$disasterNumber" /> of 1
  -->
      </td>
    </tr>

  </xsl:template>

  <!-- template: printDisaster1-->
  <xsl:template name="printDisaster1">
    <xsl:param name="disasterNumber" />

    <xsl:call-template name="printBeforeItem1" />

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="1" style='border-bottom:none'>1. STATE NAME</td>
      <td colspan="2" style='border-bottom:none'>2. AGENCY NAME</td>
      <td colspan="10" style='border-bottom:none'>3. AGENCY CODE (7 Digits)</td>
      <td colspan="2" style='border-bottom:none'>4. DISASTER DATE</td>
    </tr>
    
    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="1" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none;font-weight:bold;mso-char-indent-count:1' >
        <xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
      </td>
      <td colspan="10" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='132']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:84.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        5. BRIEF DESCRIPTION OF AREA AFFECTED (counties, cities, towns, etc., located within area of disaster.)<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='155']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="3" style='border-bottom:none;'>
        6. PRESIDENTIAL DECLARATION<br/>
        &#160;&#160;&#160;
        <xsl:choose>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1106']/Column[@ColumnOrder='1']/@Value = 1">
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>YES&#160;&#160;&#160;&#160;__NO
          </xsl:when>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1106']/Column[@ColumnOrder='1']/@Value = 0">
            __YES&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
          </xsl:when>
          <xsl:otherwise>
            __YES&#160;&#160;__NO
          </xsl:otherwise>
        </xsl:choose>

      </td>
      <td colspan="12" style='border-bottom:none;'>7. TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>8. APPLICATION PERIOD</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='1']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> FLOOD
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='1']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> HURRICANE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='1']/@Value = 3">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> TORNADO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:otherwise>
      </xsl:choose>



      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12110']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;&#160;THROUGH<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12110']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>


      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='1']/@Value = 5">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WINTER STORM
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='1']/@Value = 6">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WILDFIRE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='1']/@Value = 9">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>
            OTHER(Specify)
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:otherwise>
      </xsl:choose>

      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>
        <xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='1']/@Value = 9">
          <span style='text-decoration:underline;font-weight:bold;'>
            &#160;
            <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='1157']/Column[@ColumnOrder='2']/@TextValue"/>
            &#160;
          </span>
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>9. BENEFIT PERIOD OF ISSUANCE</td>
      <td colspan="12" style='border-bottom:none;'>10. ALLOTMENT ISSUED TO EACH HOUSEHOLD</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>&#160;&#160;THROUGH</td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;NEW HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13115']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>1 MONTH MAXIMUM ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
              &#160;<xsl:value-of select="$item10New1"/>&#160;
            </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>

    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" rowspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12612']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" rowspan="2" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;
        <span style='font-weight:bold;color:blue'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='12612']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ONGOING HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13118']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>SUPPLEMENT UP TO THE MAX. ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
              &#160;<xsl:value-of select="$item10Ongoing1"/>&#160;
            </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__ OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="5" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;AUTOMATIC SUPPLEMENTS?</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13121']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> YES ___NO
          </td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='13121']/Column[@ColumnOrder='2']/@Value = 0">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            ___ YES <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> NO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>___ YES ___ NO</td>
        </xsl:otherwise>
      </xsl:choose>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;'></td>

    </tr>

    <xsl:call-template name="columnHeader11" />

    <xsl:call-template name="printRow11_1" />

    <xsl:call-template name="printEmptyRow">
      <xsl:with-param name="totalEmptyLength" select="$emptyRow1"/>
    </xsl:call-template>

    <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
    <!--<xsl:choose>
      <xsl:when test="$totalNumberProjectArea1 &gt; $item11Length">
        <xsl:call-template name="printTotalEmpty" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:call-template name="printTotal1" />
      </xsl:otherwise>
    </xsl:choose>-->
    <xsl:call-template name="printTotal1" />

    <tr style='mso-height-source:userset;height:105.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        12. REMARKS <i>(if more space is needed, attach sheet)</i><br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='14024']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <xsl:call-template name="printFromItem13">
      <xsl:with-param name="disasterNumber" select="$disasterNumber"/>
    </xsl:call-template>

  </xsl:template>

  <!-- template: printDisaster2-->
  <xsl:template name="printDisaster2">
    <xsl:param name="disasterNumber" />

    <xsl:call-template name="printBeforeItem1" />

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="1" style='border-bottom:none'>1. STATE NAME</td>
      <td colspan="2" style='border-bottom:none'>2. AGENCY NAME</td>
      <td colspan="10" style='border-bottom:none'>3. AGENCY CODE (7 Digits)</td>
      <td colspan="2" style='border-bottom:none'>4. DISASTER DATE</td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="1" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none;font-weight:bold;mso-char-indent-count:1' >
        <xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
      </td>
      <td colspan="10" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='232']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:84.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        5. BRIEF DESCRIPTION OF AREA AFFECTED (counties, cities, towns, etc., located within area of disaster.)<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='255']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="3" style='border-bottom:none;'>
        6. PRESIDENTIAL DECLARATION<br/>
        &#160;&#160;&#160;
        <xsl:choose>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2106']/Column[@ColumnOrder='1']/@Value = 1">
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>YES&#160;&#160;&#160;&#160;__NO
          </xsl:when>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2106']/Column[@ColumnOrder='1']/@Value = 0">
            __YES&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
          </xsl:when>
          <xsl:otherwise>
            __YES&#160;&#160;__NO
          </xsl:otherwise>
        </xsl:choose>

      </td>
      <td colspan="12" style='border-bottom:none;'>7. TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>8. APPLICATION PERIOD</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='1']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> FLOOD
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='1']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> HURRICANE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='1']/@Value = 3">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> TORNADO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:otherwise>
      </xsl:choose>



      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='22110']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;&#160;THROUGH<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='22110']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>


      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='1']/@Value = 5">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WINTER STORM
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='1']/@Value = 6">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WILDFIRE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='1']/@Value = 9">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>
            OTHER(Specify)
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:otherwise>
      </xsl:choose>

      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>
        <xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='1']/@Value = 9">
          <span style='text-decoration:underline;font-weight:bold;'>
            &#160;
            <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='2157']/Column[@ColumnOrder='2']/@TextValue"/>
            &#160;
          </span>
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>9. BENEFIT PERIOD OF ISSUANCE</td>
      <td colspan="12" style='border-bottom:none;'>10. ALLOTMENT ISSUED TO EACH HOUSEHOLD</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>&#160;&#160;THROUGH</td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;NEW HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23115']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>1 MONTH MAXIMUM ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
            &#160;<xsl:value-of select="$item10New2"/>&#160;
          </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>

    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" rowspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='22611']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" rowspan="2" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;
        <span style='font-weight:bold;color:blue'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='22611']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ONGOING HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23118']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>SUPPLEMENT UP TO THE MAX. ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
              &#160;<xsl:value-of select="$item10Ongoing2"/>&#160;
            </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__ OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="5" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;AUTOMATIC SUPPLEMENTS?</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23121']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> YES ___NO
          </td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='23121']/Column[@ColumnOrder='2']/@Value = 0">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            ___ YES <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> NO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>___ YES ___ NO</td>
        </xsl:otherwise>
      </xsl:choose>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;'></td>

    </tr>

    <xsl:call-template name="columnHeader11" />

    <xsl:call-template name="printRow11_2" />

    <xsl:call-template name="printEmptyRow">
      <xsl:with-param name="totalEmptyLength" select="$emptyRow2"/>
    </xsl:call-template>

    <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
    <!--<xsl:choose>
      <xsl:when test="$totalNumberProjectArea2 &gt; $item11Length">
        <xsl:call-template name="printTotalEmpty" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:call-template name="printTotal2" />
      </xsl:otherwise>
    </xsl:choose>-->
    <xsl:call-template name="printTotal2" />


    <tr style='mso-height-source:userset;height:105.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        12. REMARKS <i>(if more space is needed, attach sheet)</i><br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='24024']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <xsl:call-template name="printFromItem13">
      <xsl:with-param name="disasterNumber" select="$disasterNumber"/>
    </xsl:call-template>

  </xsl:template>

  <!-- template: printDisaster3-->
  <xsl:template name="printDisaster3">
    <xsl:param name="disasterNumber" />

    <xsl:call-template name="printBeforeItem1" />

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="1" style='border-bottom:none'>1. STATE NAME</td>
      <td colspan="2" style='border-bottom:none'>2. AGENCY NAME</td>
      <td colspan="10" style='border-bottom:none'>3. AGENCY CODE (7 Digits)</td>
      <td colspan="2" style='border-bottom:none'>4. DISASTER DATE</td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="1" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none;font-weight:bold;mso-char-indent-count:1' >
        <xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
      </td>
      <td colspan="10" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='332']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:84.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        5. BRIEF DESCRIPTION OF AREA AFFECTED (counties, cities, towns, etc., located within area of disaster.)<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='355']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="3" style='border-bottom:none;'>
        6. PRESIDENTIAL DECLARATION<br/>
        &#160;&#160;&#160;
        <xsl:choose>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3106']/Column[@ColumnOrder='1']/@Value = 1">
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>YES&#160;&#160;&#160;&#160;__NO
          </xsl:when>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3106']/Column[@ColumnOrder='1']/@Value = 0">
            __YES&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
          </xsl:when>
          <xsl:otherwise>
            __YES&#160;&#160;__NO
          </xsl:otherwise>
        </xsl:choose>

      </td>
      <td colspan="12" style='border-bottom:none;'>7. TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>8. APPLICATION PERIOD</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='1']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> FLOOD
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='1']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> HURRICANE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='1']/@Value = 3">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> TORNADO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:otherwise>
      </xsl:choose>



      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='32110']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;&#160;THROUGH<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='32110']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>


      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='1']/@Value = 5">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WINTER STORM
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='1']/@Value = 6">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WILDFIRE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='1']/@Value = 9">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>
            OTHER(Specify)
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:otherwise>
      </xsl:choose>

      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>
        <xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='1']/@Value = 9">
          <span style='text-decoration:underline;font-weight:bold;'>
            &#160;
            <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='3157']/Column[@ColumnOrder='2']/@TextValue"/>
            &#160;
          </span>
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>9. BENEFIT PERIOD OF ISSUANCE</td>
      <td colspan="12" style='border-bottom:none;'>10. ALLOTMENT ISSUED TO EACH HOUSEHOLD</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>&#160;&#160;THROUGH</td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;NEW HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33115']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>1 MONTH MAXIMUM ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
            &#160;<xsl:value-of select="$item10New3"/>&#160;
          </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>

    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" rowspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='32611']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" rowspan="2" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;
        <span style='font-weight:bold;color:blue'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='32611']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ONGOING HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33118']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>SUPPLEMENT UP TO THE MAX. ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
              &#160;<xsl:value-of select="$item10Ongoing3"/>&#160;
            </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__ OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="5" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;AUTOMATIC SUPPLEMENTS?</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33121']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> YES ___NO
          </td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='33121']/Column[@ColumnOrder='2']/@Value = 0">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            ___ YES <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> NO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>___ YES ___ NO</td>
        </xsl:otherwise>
      </xsl:choose>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;'></td>

    </tr>

    <xsl:call-template name="columnHeader11" />

    <xsl:call-template name="printRow11_3" />

    <xsl:call-template name="printEmptyRow">
      <xsl:with-param name="totalEmptyLength" select="$emptyRow3"/>
    </xsl:call-template>

    <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
    <!--<xsl:choose>
      <xsl:when test="$totalNumberProjectArea3 &gt; $item11Length">
        <xsl:call-template name="printTotalEmpty" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:call-template name="printTotal3" />
      </xsl:otherwise>
    </xsl:choose>-->
    <xsl:call-template name="printTotal3" />


    <tr style='mso-height-source:userset;height:105.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        12. REMARKS <i>(if more space is needed, attach sheet)</i><br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='34024']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <xsl:call-template name="printFromItem13">
      <xsl:with-param name="disasterNumber" select="$disasterNumber"/>
    </xsl:call-template>

  </xsl:template>

  <!-- template: printDisaster4-->
  <xsl:template name="printDisaster4">
    <xsl:param name="disasterNumber" />

    <xsl:call-template name="printBeforeItem1" />

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="1" style='border-bottom:none'>1. STATE NAME</td>
      <td colspan="2" style='border-bottom:none'>2. AGENCY NAME</td>
      <td colspan="10" style='border-bottom:none'>3. AGENCY CODE (7 Digits)</td>
      <td colspan="2" style='border-bottom:none'>4. DISASTER DATE</td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="1" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@State"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none;font-weight:bold;mso-char-indent-count:1' >
        <xsl:value-of select="/Submissions/Submission/Agency/@Name"/>
      </td>
      <td colspan="10" style='border-top:none;border-bottom:none;font-weight:bold;'>
        &#160;&#160;&#160;&#160;<xsl:value-of select="/Submissions/Submission/Agency/@AgencyId"/>
      </td>
      <td colspan="2" style='border-top:none;border-bottom:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='432']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:84.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        5. BRIEF DESCRIPTION OF AREA AFFECTED (counties, cities, towns, etc., located within area of disaster.)<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='455']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="3" style='border-bottom:none;'>
        6. PRESIDENTIAL DECLARATION<br/>
        &#160;&#160;&#160;
        <xsl:choose>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4106']/Column[@ColumnOrder='1']/@Value = 1">
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>YES&#160;&#160;&#160;&#160;__NO
          </xsl:when>
          <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4106']/Column[@ColumnOrder='1']/@Value = 0">
            __YES&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>&#160;NO
          </xsl:when>
          <xsl:otherwise>
            __YES&#160;&#160;__NO
          </xsl:otherwise>
        </xsl:choose>

      </td>
      <td colspan="12" style='border-bottom:none;'>7. TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>8. APPLICATION PERIOD</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='1']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> FLOOD
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='1']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> HURRICANE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='1']/@Value = 3">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> TORNADO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ FLOOD</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ HURRICANE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ TORNADO</td>
        </xsl:otherwise>
      </xsl:choose>



      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'></td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42110']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;&#160;THROUGH<br/>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;<xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42110']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>


      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='1']/@Value = 5">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            &#160;&#160;&#160;&#160;<span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WINTER STORM
          </td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='1']/@Value = 6">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> WILDFIRE
          </td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='1']/@Value = 9">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>
            OTHER(Specify)
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>&#160;&#160;&#160;&#160;__ WINTER STORM</td>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ WILDFIRE</td>
          <td colspan="2" style='border-top:none;border-bottom:none;border-left:none;border-right:none'>__ OTHER(Specify)___</td>
        </xsl:otherwise>
      </xsl:choose>

      <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;'>
        <xsl:if test="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='1']/@Value = 9">
          <span style='text-decoration:underline;font-weight:bold;'>
            &#160;
            <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='4157']/Column[@ColumnOrder='2']/@TextValue"/>
            &#160;
          </span>
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="3" style='border-bottom:none'>9. BENEFIT PERIOD OF ISSUANCE</td>
      <td colspan="12" style='border-bottom:none;'>10. ALLOTMENT ISSUED TO EACH HOUSEHOLD</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        &#160;&#160;&#160;&#160;FROM
      </td>
      <td colspan="1" style='border-top:none;border-bottom:none;border-left:none'>&#160;&#160;THROUGH</td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;NEW HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43115']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>1 MONTH MAXIMUM ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43115']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
            &#160;<xsl:value-of select="$item10New4"/>&#160;
          </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__1 MONTH MAXIMUM ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>

    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" rowspan="2" style='border-top:none;border-bottom:none;border-right:none'>
        <span style='font-weight:bold;color:blue'>
          &#160;&#160;&#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42611']/Column[@ColumnOrder='2']/@TextValue"/>
        </span>
      </td>
      <td colspan="1" rowspan="2" style='border-top:none;border-bottom:none;border-left:none'>
        &#160;
        <span style='font-weight:bold;color:blue'>
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='42611']/Column[@ColumnOrder='4']/@TextValue"/>
        </span>
      </td>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;ONGOING HOUSEHOLDS:</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43118']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span>SUPPLEMENT UP TO THE MAX. ALLOTMENT
          </td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__OTHER (Specify)_________</td>
        </xsl:when>
        <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
        <!--<xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)_________
          </td>
        </xsl:when>-->
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43118']/Column[@ColumnOrder='2']/@Value = 2">
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> OTHER (Specify)
            <span style='text-decoration:underline;font-weight:bold;'>
              &#160;<xsl:value-of select="$item10Ongoing4"/>&#160;
            </span>
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>__SUPPLEMENT UP TO THE MAX. ALLOTMENT</td>
          <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;font-size:6.3pt;'>__ OTHER (Specify)_________</td>
        </xsl:otherwise>
      </xsl:choose>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="5" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>&#160;&#160;&#160;&#160;&#160;&#160;&#160;&#160;AUTOMATIC SUPPLEMENTS?</td>

      <xsl:choose>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43121']/Column[@ColumnOrder='2']/@Value = 1">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> YES ___NO
          </td>
        </xsl:when>
        <xsl:when test="/Submissions/Submission/SubmissionData/Row[@RowOrder='43121']/Column[@ColumnOrder='2']/@Value = 0">
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>
            ___ YES <span style='text-decoration:underline;font-weight:bold;'>&#160;X&#160;</span> NO
          </td>
        </xsl:when>
        <xsl:otherwise>
          <td colspan="3" style='border-top:none;border-bottom:none;border-left:none;border-right:none;font-size:6.3pt;'>___ YES ___ NO</td>
        </xsl:otherwise>
      </xsl:choose>
      <td colspan="4" style='border-top:none;border-bottom:none;border-left:none;'></td>

    </tr>

    <xsl:call-template name="columnHeader11" />

    <xsl:call-template name="printRow11_4" />

    <xsl:call-template name="printEmptyRow">
      <xsl:with-param name="totalEmptyLength" select="$emptyRow4"/>
    </xsl:call-template>

    <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
    <!--<xsl:choose>
      <xsl:when test="$totalNumberProjectArea4 &gt; $item11Length">
        <xsl:call-template name="printTotalEmpty" />
      </xsl:when>
      <xsl:otherwise>
        <xsl:call-template name="printTotal4" />
      </xsl:otherwise>
    </xsl:choose>-->
    <xsl:call-template name="printTotal4" />


    <tr style='mso-height-source:userset;height:105.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        12. REMARKS <i>(if more space is needed, attach sheet)</i><br/>
        <span style='font-weight:bold;color:blue'>
          &#160;
          <xsl:value-of select="/Submissions/Submission/SubmissionData/Row[@RowOrder='44024']/Column[@ColumnOrder='1']/@TextValue"/>
        </span>
      </td>
    </tr>

    <xsl:call-template name="printFromItem13">
      <xsl:with-param name="disasterNumber" select="$disasterNumber"/>
    </xsl:call-template>

  </xsl:template>

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printRow11_1_remaining">

    <xsl:call-template name="columnHeader11"/>

    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='1' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder1+$item11Length -1) and (@SortOrder &lt; $startSortOrder2) ]">
      <xsl:sort select="@RowIdentifier"/>
      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

    <xsl:call-template name="printTotal1"/>

  </xsl:template>-->

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printRow11_2_remaining">

    <xsl:call-template name="columnHeader11"/>

    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='2' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder2+$item11Length -1) and (@SortOrder &lt; $startSortOrder3) ]">
      <xsl:sort select="@RowIdentifier"/>
      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

    <xsl:call-template name="printTotal2"/>

  </xsl:template>-->

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printRow11_3_remaining">

    <xsl:call-template name="columnHeader11"/>

    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='3' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder3+$item11Length -1) and (@SortOrder &lt; $startSortOrder4) ]">
      <xsl:sort select="@RowIdentifier"/>
      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

    <xsl:call-template name="printTotal3"/>

  </xsl:template>-->

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printRow11_4_remaining">

    <xsl:call-template name="columnHeader11"/>

    <xsl:for-each select="/Submissions/Submission/SubmissionData/Row[@PageNumber='4' and @RowNumber='11' and (@SortOrder &gt; $startSortOrder4+$item11Length -1) ]">
      <xsl:sort select="@RowIdentifier"/>
      <tr style='mso-height-source:userset;'>

        <td colspan="3" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 3]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 4]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 5]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 6]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;border-right: 1.0pt #606060;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 7]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 8]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;'>
          <span style='font-weight:bold;color:blue;'>
            <xsl:value-of select="Column[@ColumnOrder = 9]/@TextValue"/>
          </span>
        </td>
        <td colspan="2" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 10]/@TextValue"/>
          </span>
        </td>
        <td colspan="1" style='border-bottom:none;vertical-align:middle;mso-number-format:"#,##0.00_);\(#,##0.00\)"'>
          <span style='font-weight:bold;'>
            <xsl:value-of select="Column[@ColumnOrder = 11]/@TextValue"/>
          </span>
        </td>
      </tr>

    </xsl:for-each>

    <xsl:call-template name="printTotal4"/>

  </xsl:template>-->

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printAttachment1">

    <tr style='mso-height-source:userset;height:2pt;font-weight:bold;'>
      <td colspan="15" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        <div align="right"></div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
      <td colspan="15" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
        Attachment for Disaster 1
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='1178']/Column[@ColumnOrder = 1]/@Value = 1">
          Flood
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='1178']/Column[@ColumnOrder = 2]/@Value = 1">
          Hurricane
        </xsl:if>
      </td>
      <td colspan="4" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='1179']/Column[@ColumnOrder = 1]/@Value = 1">
          Tornado
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='1179']/Column[@ColumnOrder = 2]/@Value = 1">
          Winter Storm
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='11710']/Column[@ColumnOrder = 1]/@Value = 1">
          Wild Fire
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER (OTHER)</td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='1178']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='1178']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='1179']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='1179']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='11710']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='11710']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        NEW HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13116']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13117']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        ONGOING HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13119']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='13120']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <xsl:if test="$totalNumberProjectArea1 &gt; $item11Length">
      <xsl:call-template name="printRow11_1_remaining"/>
    </xsl:if>

  </xsl:template>-->

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printAttachment2">

    <tr style='mso-height-source:userset;height:2pt;font-weight:bold;'>
      <td colspan="15" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        <div align="right"></div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
      <td colspan="15" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
        Attachment for Disaster 2
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='2178']/Column[@ColumnOrder = 1]/@Value = 1">
          Flood
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='2178']/Column[@ColumnOrder = 2]/@Value = 1">
          Hurricane
        </xsl:if>
      </td>
      <td colspan="4" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='2179']/Column[@ColumnOrder = 1]/@Value = 1">
          Tornado
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='2179']/Column[@ColumnOrder = 2]/@Value = 1">
          Winter Storm
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='21710']/Column[@ColumnOrder = 1]/@Value = 1">
          Wild Fire
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER (OTHER)</td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='2178']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='2178']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='2179']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='2179']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='21710']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='21710']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        NEW HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23116']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23117']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        ONGOING HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23119']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='23120']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <xsl:if test="$totalNumberProjectArea2 &gt; $item11Length">
      <xsl:call-template name="printRow11_2_remaining"/>
    </xsl:if>

  </xsl:template>-->

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printAttachment3">

    <tr style='mso-height-source:userset;height:2pt;font-weight:bold;'>
      <td colspan="15" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        <div align="right"></div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
      <td colspan="15" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
        Attachment for Disaster 3
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='3178']/Column[@ColumnOrder = 1]/@Value = 1">
          Flood
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='3178']/Column[@ColumnOrder = 2]/@Value = 1">
          Hurricane
        </xsl:if>
      </td>
      <td colspan="4" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='3179']/Column[@ColumnOrder = 1]/@Value = 1">
          Tornado
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='3179']/Column[@ColumnOrder = 2]/@Value = 1">
          Winter Storm
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='31710']/Column[@ColumnOrder = 1]/@Value = 1">
          Wild Fire
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER (OTHER)</td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='3178']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='3178']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='3179']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='3179']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='31710']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='31710']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        NEW HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33116']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33117']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        ONGOING HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33119']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='33120']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <xsl:if test="$totalNumberProjectArea3 &gt; $item11Length">
      <xsl:call-template name="printRow11_3_remaining"/>
    </xsl:if>

  </xsl:template>-->

  <!--///CR3868; Changed By: EWu; Purpose: Revise 292B Excel stylesheet; List of other components affected: None-->
  <!--<xsl:template name="printAttachment4">

    <tr style='mso-height-source:userset;height:2pt;font-weight:bold;'>
      <td colspan="15" style='vertical-align:justify;font-size:6pt;border-top:none;border-bottom:none;border-left:none;border-right:none;'>
        <div align="right"></div>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;text-align:center;'>
      <td colspan="15" style='border-left:none;border-right:none;border-top:none;vertical-align:middle;font-weight:bold;font-size:16pt;'>
        Attachment for Disaster 4
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER</td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="2" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='4178']/Column[@ColumnOrder = 1]/@Value = 1">
          Flood
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='4178']/Column[@ColumnOrder = 2]/@Value = 1">
          Hurricane
        </xsl:if>
      </td>
      <td colspan="4" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='4179']/Column[@ColumnOrder = 1]/@Value = 1">
          Tornado
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='4179']/Column[@ColumnOrder = 2]/@Value = 1">
          Winter Storm
        </xsl:if>
      </td>
      <td colspan="3" style='border-bottom:none'>
        <xsl:if test="Submissions/Submission/SubmissionData/Row[@RowOrder='41710']/Column[@ColumnOrder = 1]/@Value = 1">
          Wild Fire
        </xsl:if>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>7. SECONDARY TYPE OF DISASTER (OTHER)</td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='4178']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='4178']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='4179']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='4179']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='41710']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='41710']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        NEW HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43116']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43117']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <tr style='mso-height-source:userset;height:24.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        10. ALLOTMENT ISSUED TO EACH HOUSEHOLD<br/>
        ONGOING HOUSEHOLDS: (OTHER)
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43119']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder = 2]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder = 3]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder = 4]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style='border-bottom:none'>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder = 5]/@TextValue"/>
      </td>
    </tr>
    <tr style='mso-height-source:userset;height:12.0pt;'>
      <td colspan="15" style=''>
        <xsl:value-of select="Submissions/Submission/SubmissionData/Row[@RowOrder='43120']/Column[@ColumnOrder = 6]/@TextValue"/>
      </td>
    </tr>

    <xsl:if test="$totalNumberProjectArea4 &gt; $item11Length">
      <xsl:call-template name="printRow11_4_remaining"/>
    </xsl:if>

  </xsl:template>-->

</xsl:stylesheet>