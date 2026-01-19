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
<xsl:template match="s:Schema[../../../@Format='UP.ADO']"
  xmlns:s='uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882'
  xmlns:dt='uuid:C2F41010-65B3-11d1-A29F-00AA00C14882'
  xmlns:rs='urn:schemas-microsoft-com:rowset'>
  <xsl:copy>
    <xsl:apply-templates select="@*"/>

  <xsl:for-each select="s:ElementType">
    <xsl:copy>
      <xsl:apply-templates select="@*"/>
      
      <xsl:apply-templates select="s:AttributeType"/>
 
       <s:AttributeType name="updastate" rs:number="{count(s:AttributeType)+1}" rs:writeunknown="true">
          <s:datatype dt:type="string" dt:maxLength="1" rs:fixedlength="true" rs:maybenull="false" />
        </s:AttributeType>
      <xsl:apply-templates select="s:extends"/>     
    </xsl:copy>

  </xsl:for-each>



  </xsl:copy>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template especifico -->
<xsl:template match="z:row[../../../../@Format='UP.ADO']"
  xmlns:z='#RowsetSchema'>
  <xsl:copy>
    <xsl:apply-templates select="@*"/>
    <xsl:attribute name="updastate">N</xsl:attribute>
  </xsl:copy>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template especifico -->
<xsl:template match="rs:delete"
  xmlns:rs='urn:schemas-microsoft-com:rowset'
  xmlns:z='#RowsetSchema'>
  <xsl:for-each select="z:row">
    <xsl:copy>
      <xsl:apply-templates select="@*"/>
      <xsl:attribute name="updastate">D</xsl:attribute>
    </xsl:copy>
  </xsl:for-each>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template especifico -->
<xsl:template match="rs:insert"
  xmlns:rs='urn:schemas-microsoft-com:rowset'
  xmlns:z='#RowsetSchema'>
  <xsl:for-each select="z:row">
    <xsl:copy>
      <xsl:apply-templates select="@*"/>
      <xsl:attribute name="updastate">I</xsl:attribute>
    </xsl:copy>
  </xsl:for-each>
</xsl:template>
<!-- - - - - - - - - - - - - - - - template especifico -->
<xsl:template match="rs:update"
  xmlns:s='uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882'
  xmlns:rs='urn:schemas-microsoft-com:rowset'
  xmlns:z='#RowsetSchema'>
  <z:row>
    <xsl:variable name='CurrUpdate' select='.' />
    <xsl:for-each select='../../s:Schema/s:ElementType/s:AttributeType/@name'>
      <xsl:choose>
        <xsl:when test='$CurrUpdate/z:row/@*[name()=current()]'>
          <xsl:attribute name='{.}'><xsl:value-of select='$CurrUpdate/z:row/@*[name()=current()]'/></xsl:attribute>
        </xsl:when>
        <xsl:when test='$CurrUpdate/rs:original/z:row/@*[name()=current()]'>
          <xsl:attribute name='{.}'><xsl:value-of select='$CurrUpdate/rs:original/z:row/@*[name()=current()]'/></xsl:attribute>
        </xsl:when>
      </xsl:choose>
    </xsl:for-each>
    <xsl:attribute name='updastate'>U</xsl:attribute>
  </z:row>
</xsl:template>
<!-- - - - - - - - - - - - - - - - -->
</xsl:stylesheet>