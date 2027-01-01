<?xml version="1.0" encoding="UTF-8"?>
<!--
  WordXML (Flat OPC, "Word XML Document") to REED-style TEI. XSLT 2.0.

  Pass 1: every Word paragraph becomes a <line> holding formatted segments.
          Adjacent runs with identical formatting are merged, so Word's
          arbitrary run splitting never shows in the output.
  Pass 2: lines are classified (record title, folio, location, gap, row, note).
  Pass 3: lines are grouped into record divs, entry divs and tables.

  Italic that touches a letter (It«e»m, w«i»th, pendant«es») becomes <ex>.
  Italic standing on its own stays <hi rend="italic">.

  Optional parameter: header-doc = URI of a TEI file whose teiHeader is copied
  into the output.
-->
<xsl:stylesheet xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
    xmlns:xs="http://www.w3.org/2001/XMLSchema"
    xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"
    xmlns:f="urn:local:functions"
    xmlns="http://www.tei-c.org/ns/1.0"
    xpath-default-namespace="http://www.tei-c.org/ns/1.0"
    exclude-result-prefixes="xs w pkg f"
    version="2.0">

    <!-- indent="no": automatic indenting would add spaces inside words -->
    <xsl:output method="xml" encoding="UTF-8" indent="no"/>

    <xsl:param name="header-doc" as="xs:string" select="''"/>
    <xsl:param name="company" as="xs:string" select="'#PewC'"/>

    <xsl:variable name="dash" as="xs:string" select="'(———|------)'"/>
    <xsl:variable name="folio-re" as="xs:string"
        select="'^(f|p)\.?\s?(\d+[rv]?)\s*([\(\[].*)?$'"/>

    <!-- ===================== PASS 1: runs to segments ===================== -->

    <xsl:function name="f:on" as="xs:boolean">
        <xsl:param name="e" as="element()?"/>
        <xsl:sequence select="exists($e) and not($e/@w:val = ('0', 'false', 'none'))"/>
    </xsl:function>

    <xsl:function name="f:key" as="xs:string">
        <xsl:param name="s" as="element()"/>
        <xsl:sequence select="concat($s/@i, $s/@b, $s/@strike, $s/@sup, $s/@hl)"/>
    </xsl:function>

    <xsl:template name="line">
        <xsl:variable name="raw" as="element()*">
            <xsl:for-each select=".//w:r[not(ancestor::w:del) and not(ancestor::w:txbxContent)]">
                <!-- only real text: drawing offsets, font and image data are never read -->
                <xsl:variable name="t" as="xs:string" select="string-join(
                    for $c in (w:t | w:tab | w:br | w:noBreakHyphen)
                    return if ($c/self::w:t) then string($c)
                           else if ($c/self::w:noBreakHyphen) then '-' else ' ', '')"/>
                <xsl:if test="$t ne ''">
                    <seg i="{number(f:on(w:rPr/w:i))}"
                         b="{number(f:on(w:rPr/w:b))}"
                         strike="{number(f:on(w:rPr/w:strike) or f:on(w:rPr/w:dstrike))}"
                         sup="{number(w:rPr/w:vertAlign/@w:val = 'superscript'
                                      and normalize-space($t) ne '')}"
                         hl="{number(f:on(w:rPr/w:highlight))}">
                        <xsl:value-of select="$t"/>
                    </seg>
                </xsl:if>
            </xsl:for-each>
        </xsl:variable>
        <line>
            <xsl:for-each-group select="$raw" group-adjacent="f:key(.)">
                <seg>
                    <xsl:copy-of select="@*"/>
                    <xsl:value-of select="current-group()" separator=""/>
                </seg>
            </xsl:for-each-group>
        </line>
    </xsl:template>

    <!-- Mark expansions: italic touching a letter. Edge spaces move outside. -->
    <xsl:function name="f:mark-ex" as="element()">
        <xsl:param name="line" as="element()"/>
        <line>
            <xsl:for-each select="$line/seg">
                <xsl:variable name="s" select="."/>
                <xsl:variable name="before"
                    select="string-join(preceding-sibling::seg, '')"/>
                <xsl:variable name="after"
                    select="string-join(following-sibling::seg, '')"/>
                <xsl:variable name="core" select="replace(., '^\s+|\s+$', '')"/>
                <xsl:variable name="lead" select="substring-before(., substring($core, 1, 1))"/>
                <xsl:variable name="ex" as="xs:boolean" select="
                    @i = '1' and $core ne '' and (
                      ($lead = '' and matches($before, '\p{L}$'))
                      or (matches(., '\S$') and matches($after, '^\p{L}')))"/>
                <xsl:choose>
                    <xsl:when test="$ex">
                        <xsl:if test="$lead ne ''">
                            <seg i="0" b="0" strike="{@strike}" sup="0" hl="0" ex="0">
                                <xsl:value-of select="$lead"/>
                            </seg>
                        </xsl:if>
                        <seg ex="1">
                            <xsl:copy-of select="$s/@*"/>
                            <xsl:value-of select="$core"/>
                        </seg>
                        <xsl:variable name="trail" select="substring($s, string-length(concat($lead, $core)) + 1)"/>
                        <xsl:if test="$trail ne ''">
                            <seg i="0" b="0" strike="{@strike}" sup="0" hl="0" ex="0">
                                <xsl:value-of select="$trail"/>
                            </seg>
                        </xsl:if>
                    </xsl:when>
                    <xsl:otherwise>
                        <seg ex="0">
                            <xsl:copy-of select="$s/@*"/>
                            <xsl:value-of select="$s"/>
                        </seg>
                    </xsl:otherwise>
                </xsl:choose>
            </xsl:for-each>
        </line>
    </xsl:function>

    <!-- Segments between two character offsets, keeping their formatting -->
    <xsl:function name="f:slice" as="element()*">
        <xsl:param name="segs" as="element()*"/>
        <xsl:param name="from" as="xs:integer"/>
        <xsl:param name="to" as="xs:integer"/>
        <xsl:for-each select="$segs">
            <xsl:variable name="start"
                select="string-length(string-join(preceding-sibling::seg, ''))"/>
            <xsl:variable name="a" select="max(($from - $start, 0))"/>
            <xsl:variable name="z" select="min(($to - $start, string-length(.)))"/>
            <xsl:if test="$z gt $a">
                <seg>
                    <xsl:copy-of select="@*"/>
                    <xsl:value-of select="substring(., $a + 1, $z - $a)"/>
                </seg>
            </xsl:if>
        </xsl:for-each>
    </xsl:function>

    <!-- ===================== Inline output ===================== -->

    <xsl:template name="inline">
        <xsl:param name="segs" as="element()*"/>
        <xsl:for-each-group select="$segs" group-adjacent="string(@strike)">
            <xsl:choose>
                <xsl:when test="current-grouping-key() = '1'">
                    <hi rend="strikethrough">
                        <xsl:apply-templates select="current-group()" mode="seg"/>
                    </hi>
                </xsl:when>
                <xsl:otherwise>
                    <xsl:apply-templates select="current-group()" mode="seg"/>
                </xsl:otherwise>
            </xsl:choose>
        </xsl:for-each-group>
    </xsl:template>

    <xsl:template match="seg" mode="seg">
        <xsl:variable name="text" as="node()*">
            <xsl:analyze-string select="string(.)"
                regex="\[added( in)? different hand:?\]">
                <xsl:matching-substring><handShift/></xsl:matching-substring>
                <xsl:non-matching-substring>
                    <xsl:value-of select="."/>
                </xsl:non-matching-substring>
            </xsl:analyze-string>
        </xsl:variable>
        <xsl:choose>
            <xsl:when test="@ex = '1'"><ex><xsl:copy-of select="$text"/></ex></xsl:when>
            <xsl:when test="@sup = '1'"><hi rend="superscript"><xsl:copy-of select="$text"/></hi></xsl:when>
            <xsl:when test="@hl = '1'"><hi rend="highlight"><xsl:copy-of select="$text"/></hi></xsl:when>
            <xsl:when test="@i = '1' and normalize-space() ne ''"><hi rend="italic"><xsl:copy-of select="$text"/></hi></xsl:when>
            <xsl:otherwise><xsl:copy-of select="$text"/></xsl:otherwise>
        </xsl:choose>
    </xsl:template>

    <!-- ===================== PASS 2: classify ===================== -->

    <xsl:function name="f:classify" as="element()">
        <xsl:param name="line" as="element()"/>
        <xsl:variable name="t" select="normalize-space(string-join($line/seg, ''))"/>
        <xsl:variable name="bold" select="$t ne '' and
            (every $s in $line/seg[normalize-space()] satisfies $s/@b = '1')"/>
        <line type="{
            if ($t = '') then 'skip'
            else if ($bold and matches($t, 'MS\d{4}')) then
                 (if (matches($t, '^(London|LMA)')) then 'desc' else 'title-desc')
            else if ($bold) then 'title'
            else if ($t = 'END') then 'end'
            else if (matches($t, '^(…|\.\.\.)$')) then 'gap'
            else if (matches($t, $folio-re)) then 'folio'
            else if (matches($t, '^\[In (the|ye) [^\]]*(\[[^\]]*\])?[^\]]*\]$')) then 'place'
            else if (matches($t, '^\[(header|marginal|line)[^\]]*\]?$')) then 'note'
            else 'row'}" text="{$t}">
            <xsl:copy-of select="$line/seg"/>
        </line>
    </xsl:function>

    <!-- ===================== Root ===================== -->

    <xsl:template match="/">
        <xsl:processing-instruction name="xml-model">href="http://www.tei-c.org/release/xml/tei/custom/schema/relaxng/tei_all.rng" type="application/xml" schematypens="http://relaxng.org/ns/structure/1.0"</xsl:processing-instruction>
        <xsl:text>&#10;</xsl:text>
        <xsl:processing-instruction name="xml-model">href="https://raw.githubusercontent.com/LEAF-VRE/schemas/refs/heads/main/reed/out/reed.rng" type="application/xml" schematypens="http://purl.oclc.org/dsdl/schematron"</xsl:processing-instruction>
        <xsl:text>&#10;</xsl:text>
        <xsl:processing-instruction name="xml-stylesheet">type="text/css" href="https://raw.githubusercontent.com/LEAF-VRE/code_snippets/refs/heads/main/CSS/leaf.css"</xsl:processing-instruction>
        <xsl:text>&#10;</xsl:text>

        <xsl:variable name="body" select="//w:body"/>
        <xsl:if test="empty($body)">
            <xsl:message terminate="yes">No w:body found. Save from Word as "Word XML Document (*.xml)".</xsl:message>
        </xsl:if>

        <xsl:variable name="lines" as="element()*">
            <xsl:for-each select="$body//w:p[not(ancestor::w:txbxContent)]">
                <xsl:variable name="raw" as="element()">
                    <xsl:call-template name="line"/>
                </xsl:variable>
                <xsl:sequence select="f:classify(f:mark-ex($raw))"/>
            </xsl:for-each>
        </xsl:variable>
        <!-- a sequence in one temporary tree, so siblings can be inspected -->
        <xsl:variable name="doc" as="element()">
            <lines><xsl:copy-of select="$lines[@type ne 'skip']"/></lines>
        </xsl:variable>

        <TEI>
            <xsl:choose>
                <xsl:when test="$header-doc ne ''">
                    <xsl:copy-of select="doc($header-doc)/TEI/teiHeader" copy-namespaces="no"/>
                </xsl:when>
                <xsl:otherwise>
                    <teiHeader>
                        <fileDesc>
                            <titleStmt><title>REED London Civic 1559-1642</title></titleStmt>
                            <publicationStmt><p>Publication Information</p></publicationStmt>
                            <sourceDesc><p>Information about the source</p></sourceDesc>
                        </fileDesc>
                    </teiHeader>
                </xsl:otherwise>
            </xsl:choose>
            <xsl:text>&#10;</xsl:text>
            <text corresp="{$company}">
                <body>
                    <xsl:for-each-group select="$doc/line"
                        group-starting-with="line[@type = ('title', 'title-desc')]">
                        <!-- a title with nothing under it (company name) is dropped -->
                        <xsl:if test="count(current-group()) gt 1 or @type = 'title-desc'">
                            <xsl:call-template name="record">
                                <xsl:with-param name="lines" select="current-group()"/>
                            </xsl:call-template>
                        </xsl:if>
                    </xsl:for-each-group>
                </body>
            </text>
        </TEI>
    </xsl:template>

    <!-- ===================== PASS 3: structure ===================== -->

    <xsl:template name="record">
        <xsl:param name="lines" as="element()+"/>
        <xsl:variable name="desc" select="($lines[@type = ('desc', 'title-desc')])[1]/@text"/>
        <xsl:text>&#10;</xsl:text>
        <div type="record">
            <xsl:if test="$lines[1]/@type = ('title', 'title-desc')">
                <xsl:text>&#10;</xsl:text>
                <head>
                    <xsl:value-of select="if ($lines[1]/@type = 'title-desc')
                        then replace($lines[1]/@text, ';.*$', '') else $lines[1]/@text"/>
                </head>
            </xsl:if>
            <xsl:if test="exists($desc)">
                <xsl:text>&#10;</xsl:text>
                <xsl:comment select="concat(' ', replace($desc, '--', '- -'), ' ')"/>
                <xsl:variable name="mark" as="xs:string*">
                    <xsl:analyze-string select="$desc" regex="CLC/L/PE/[A-Z]/\d+/MS\d+(/\d+)?">
                        <xsl:matching-substring><xsl:sequence select="."/></xsl:matching-substring>
                    </xsl:analyze-string>
                </xsl:variable>
                <xsl:variable name="dates" as="xs:string*">
                    <xsl:analyze-string
                        select="concat(substring-after($desc, ($mark, '')[1]), ' ', $desc)"
                        regex="\d{{4}}-\d{{2,4}}">
                        <xsl:matching-substring><xsl:sequence select="."/></xsl:matching-substring>
                    </xsl:analyze-string>
                </xsl:variable>
                <xsl:text>&#10;</xsl:text>
                <bibl><xsl:value-of select="if (exists($mark))
                    then string-join(($mark[1], $dates[1]), '; ') else $desc"/></bibl>
            </xsl:if>
            <xsl:variable name="content"
                select="$lines[not(@type = ('title', 'title-desc', 'desc', 'end'))]"/>
            <!-- a new entry starts at a folio that follows an omission -->
            <xsl:for-each-group select="$content" group-starting-with="line[@type = 'folio']
                [matches(@text, '[\(\[]')
                     or not(preceding-sibling::line[1]/@type = ('row', 'note', 'place'))]">
                <xsl:choose>
                    <xsl:when test="@type = 'folio'">
                        <xsl:text>&#10;</xsl:text>
                        <div type="entry" xml:lang="en">
                            <xsl:call-template name="entry">
                                <xsl:with-param name="lines" select="current-group()"/>
                            </xsl:call-template>
                            <xsl:text>&#10;</xsl:text>
                        </div>
                    </xsl:when>
                    <xsl:otherwise>
                        <xsl:call-template name="blocks">
                            <xsl:with-param name="lines" select="current-group()"/>
                        </xsl:call-template>
                    </xsl:otherwise>
                </xsl:choose>
            </xsl:for-each-group>
            <xsl:text>&#10;</xsl:text>
        </div>
    </xsl:template>

    <xsl:template name="pb">
        <pb type="{if (starts-with(@text, 'p')) then 'page' else 'folio'}"
            n="{replace(@text, $folio-re, '$2')}"/>
    </xsl:template>

    <!-- editorial date and/or bracketed location after a folio number -->
    <xsl:template name="supplied">
        <xsl:param name="folio" as="element()"/>
        <xsl:param name="place" as="element()?"/>
        <xsl:variable name="date"
            select="normalize-space(replace($folio/@text, $folio-re, '$3'))"/>
        <xsl:if test="$date ne ''">
            <xsl:text> </xsl:text>
            <supplied><xsl:value-of select="$date"/></supplied>
        </xsl:if>
        <xsl:if test="exists($place)">
            <xsl:text> </xsl:text>
            <supplied><xsl:value-of select="$place/@text"/></supplied>
        </xsl:if>
    </xsl:template>

    <xsl:template name="entry">
        <xsl:param name="lines" as="element()+"/>
        <xsl:variable name="folio" select="$lines[1]"/>
        <xsl:variable name="place" select="$lines[2][@type = 'place']"/>
        <xsl:text>&#10;</xsl:text>
        <xsl:for-each select="$folio"><xsl:call-template name="pb"/></xsl:for-each>
        <xsl:text>&#10;</xsl:text>
        <head>
            <xsl:value-of select="replace($folio/@text, '\s*[\(\[].*$', '')"/>
            <xsl:call-template name="supplied">
                <xsl:with-param name="folio" select="$folio"/>
                <xsl:with-param name="place" select="$place"/>
            </xsl:call-template>
        </head>
        <xsl:call-template name="blocks">
            <xsl:with-param name="lines"
                select="subsequence($lines, if (exists($place)) then 3 else 2)"/>
        </xsl:call-template>
    </xsl:template>

    <xsl:template name="blocks">
        <xsl:param name="lines" as="element()*"/>
        <!-- gaps and bare folio breaks between two rows stay inside the table -->
        <xsl:variable name="local" as="element()">
            <lines><xsl:copy-of select="$lines"/></lines>
        </xsl:variable>
        <xsl:for-each-group select="$local/line" group-adjacent="
            @type = 'row' or
            (@type = ('gap', 'folio')
             and preceding-sibling::line[not(@type = ('gap', 'folio'))][1]/@type = 'row'
             and following-sibling::line[not(@type = ('gap', 'folio'))][1]/@type = 'row')">
            <xsl:choose>
                <xsl:when test="current-grouping-key()">
                    <xsl:text>&#10;</xsl:text>
                    <table>
                        <xsl:for-each select="current-group()">
                            <xsl:text>&#10;</xsl:text>
                            <xsl:choose>
                                <xsl:when test="@type = 'gap'"><gap/></xsl:when>
                                <xsl:when test="@type = 'folio'"><xsl:call-template name="pb"/></xsl:when>
                                <xsl:otherwise><xsl:call-template name="row"/></xsl:otherwise>
                            </xsl:choose>
                        </xsl:for-each>
                        <xsl:text>&#10;</xsl:text>
                    </table>
                </xsl:when>
                <xsl:otherwise>
                    <xsl:for-each select="current-group()">
                        <xsl:text>&#10;</xsl:text>
                        <xsl:choose>
                            <xsl:when test="@type = 'gap'"><gap/></xsl:when>
                            <xsl:when test="@type = 'folio'"><xsl:call-template name="pb"/></xsl:when>
                            <xsl:otherwise>
                                <p>
                                    <xsl:call-template name="inline">
                                        <xsl:with-param name="segs" select="seg"/>
                                    </xsl:call-template>
                                </p>
                            </xsl:otherwise>
                        </xsl:choose>
                    </xsl:for-each>
                </xsl:otherwise>
            </xsl:choose>
        </xsl:for-each-group>
    </xsl:template>

    <xsl:template name="row">
        <xsl:variable name="all" select="string-join(seg, '')"/>
        <xsl:variable name="len" select="string-length($all)"/>
        <xsl:variable name="end" select="string-length(replace($all, '\s+$', ''))"/>
        <xsl:variable name="start" select="$len - string-length(replace($all, '^\s+', ''))"/>
        <!-- offset of the leader dashes that introduce the amount -->
        <xsl:variable name="at" as="xs:integer" select="
            if (matches($all, $dash))
            then string-length(tokenize($all, $dash)[1]) else $len"/>
        <xsl:variable name="left"
            select="string-length(replace(substring($all, 1, $at), '\s+$', ''))"/>
        <row>
            <cell>
                <xsl:call-template name="inline">
                    <xsl:with-param name="segs" select="f:slice(seg, $start, $left)"/>
                </xsl:call-template>
            </cell>
            <cell>
                <xsl:call-template name="inline">
                    <xsl:with-param name="segs" select="f:slice(seg, $at, $end)"/>
                </xsl:call-template>
            </cell>
        </row>
    </xsl:template>

</xsl:stylesheet>
