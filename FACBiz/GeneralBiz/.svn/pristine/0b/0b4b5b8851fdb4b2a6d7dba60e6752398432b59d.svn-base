<?xml version='1.0'?>
<xsl:stylesheet xmlns:xsl='http://www.w3.org/1999/XSL/Transform'
  version='1.0'>
<xsl:param name='BizObjTag'>BizObject</xsl:param>
<xsl:param name='RootTag'>RootTag</xsl:param>
<xsl:param name='Action'>?</xsl:param>
<xsl:output method='xml' omit-xml-declaration='no' indent='yes'/>
<!-- - - - - - - - - - - - - - - - raiz del arbol -->
<xsl:template match="/">
  <SGC-Envelope>
    <BusinessObject><xsl:value-of select="$BizObjTag"/></BusinessObject>
    <Body>
      <xsl:element name="{$RootTag}">
        <Action><xsl:value-of select="$Action"/></Action>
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
<!-- - - - - - - - - - - - - - - - template especifico -->
<xsl:template match="Tables/@Format">
  <xsl:attribute name='Format'>DS.ADO</xsl:attribute>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template especifico -->
<xsl:template match="@rs:updatable"
  xmlns:rs='urn:schemas-microsoft-com:rowset'>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template especifico -->
<xsl:template match="rs:insert"
  xmlns:rs='urn:schemas-microsoft-com:rowset'
  xmlns:z='#RowsetSchema'>
  <xsl:apply-templates select="z:row"/>
</xsl:template>
<!-- - - - - - - - - - - - - - - - -->
</xsl:stylesheet>