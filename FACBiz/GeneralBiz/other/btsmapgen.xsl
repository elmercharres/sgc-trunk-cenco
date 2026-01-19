<?xml version='1.0'?>
<xsl:stylesheet xmlns:xsl='http://www.w3.org/1999/XSL/Transform'
  version='1.0'>
<xsl:param name='BizObjTag'>BizObject</xsl:param>
<xsl:param name='RootTag'>RootTag</xsl:param>
<xsl:output method='xml' omit-xml-declaration='no' indent='yes'/>
<!-- - - - - - - - - - - - - - - - raiz del arbol -->
<xsl:template match="/">
  <SGC-Envelope>
    <BusinessObject><xsl:value-of select="$BizObjTag"/></BusinessObject>
    <Body>
      <xsl:element name="{$RootTag}">
        <xsl:apply-templates select="Root/*"/>
      </xsl:element>
    </Body>
  </SGC-Envelope>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template default para nodos -->
<xsl:template match="*">
  <xsl:copy><xsl:apply-templates select="*|@*"/></xsl:copy>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template general para atributos -->
<xsl:template match="@*">
  <xsl:copy/>
</xsl:template>
<!-- - - - - - - - - - - - - - - - -->
</xsl:stylesheet>