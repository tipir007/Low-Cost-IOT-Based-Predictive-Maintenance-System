<?xml version="1.0" encoding="utf-8"?>
<xsl:stylesheet version="1.0"
	xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
	xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
	xmlns="http://www.w3.org/TR/REC-html40">
	<xsl:output method="html" encoding="utf-8"/>

	<xsl:template match="/">
		<xsl:call-template name="Start"/>
	</xsl:template>

	<xsl:template name="Entry">
		<xsl:call-template name="Start"/>
	</xsl:template>

	<xsl:template name="Start">
		<xsl:choose>
			<xsl:when test="b:Version">
				<xsl:text>2010.2.02</xsl:text>
			</xsl:when>
			<xsl:when test="b:XslVersion">
				<xsl:text>2008</xsl:text>
			</xsl:when>
			<xsl:when test="b:StyleName">
				<xsl:text>IPBNamaTahun</xsl:text>
			</xsl:when>
			<xsl:when test="b:StyleNameLocalized">
				<xsl:text>IPB Nama-Tahun</xsl:text>
			</xsl:when>
			<xsl:when test="b:category">
				<xsl:text>IPB</xsl:text>
			</xsl:when>
			<xsl:when test="b:GetImportantFields">
				<b:ImportantFields xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">
					<xsl:choose>
						<xsl:when test="b:GetImportantFields/b:SourceType='Book'">
							<b:ImportantField><xsl:text>b:Author/b:Author/b:NameList</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Title</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Year</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Edition</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:City</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Publisher</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:StandardNumber</xsl:text></b:ImportantField>
						</xsl:when>
						<xsl:when test="b:GetImportantFields/b:SourceType='ConferenceProceedings'">
							<b:ImportantField><xsl:text>b:Author/b:Author/b:NameList</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Title</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Year</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:ConferenceName</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:City</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Publisher</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Pages</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Comments</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:StandardNumber</xsl:text></b:ImportantField>
						</xsl:when>
						<xsl:otherwise>
							<b:ImportantField><xsl:text>b:Author/b:Author/b:NameList</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Title</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Year</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:JournalName</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Volume</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Issue</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:Pages</xsl:text></b:ImportantField>
							<b:ImportantField><xsl:text>b:StandardNumber</xsl:text></b:ImportantField>
						</xsl:otherwise>
					</xsl:choose>
				</b:ImportantFields>
			</xsl:when>
			<xsl:when test="b:Bibliography">
				<xsl:call-template name="Bibliography"/>
			</xsl:when>
			<xsl:when test="b:Citation">
				<xsl:call-template name="Citation"/>
			</xsl:when>
		</xsl:choose>
	</xsl:template>

	<xsl:template name="bib-authors">
		<xsl:for-each select="b:Author/b:Author/b:NameList/b:Person">
			<xsl:if test="position() &gt; 1">
				<xsl:text>, </xsl:text>
			</xsl:if>
			<xsl:value-of select="b:Last"/>
			<xsl:text> </xsl:text>
			<xsl:value-of select="b:First"/>
		</xsl:for-each>
	</xsl:template>

	<xsl:template name="cite-authors">
		<xsl:variable name="people" select="b:Author/b:Author/b:NameList/b:Person"/>
		<xsl:variable name="n" select="count($people)"/>
		<xsl:choose>
			<xsl:when test="$n = 0">
				<xsl:value-of select="b:Author/b:Author/b:Corporate"/>
			</xsl:when>
			<xsl:when test="$n = 1">
				<xsl:value-of select="$people[1]/b:Last"/>
			</xsl:when>
			<xsl:when test="$n = 2">
				<xsl:value-of select="$people[1]/b:Last"/>
				<xsl:text> dan </xsl:text>
				<xsl:value-of select="$people[2]/b:Last"/>
			</xsl:when>
			<xsl:otherwise>
				<xsl:value-of select="$people[1]/b:Last"/>
				<xsl:text> </xsl:text>
				<i>et al.</i>
			</xsl:otherwise>
		</xsl:choose>
	</xsl:template>

	<xsl:template name="doi-of">
		<xsl:variable name="raw">
			<xsl:choose>
				<xsl:when test="normalize-space(b:DOI) != ''">
					<xsl:value-of select="normalize-space(b:DOI)"/>
				</xsl:when>
				<xsl:otherwise>
					<xsl:value-of select="normalize-space(b:StandardNumber)"/>
				</xsl:otherwise>
			</xsl:choose>
		</xsl:variable>
		<xsl:choose>
			<xsl:when test="starts-with($raw, 'doi:')">
				<xsl:value-of select="substring-after($raw, 'doi:')"/>
			</xsl:when>
			<xsl:otherwise>
				<xsl:value-of select="$raw"/>
			</xsl:otherwise>
		</xsl:choose>
	</xsl:template>

	<xsl:template name="format-source">
		<xsl:call-template name="bib-authors"/>
		<xsl:text>. </xsl:text>
		<xsl:value-of select="b:Year"/>
		<xsl:text>. </xsl:text>
		<xsl:value-of select="b:Title"/>
		<xsl:text>.</xsl:text>
		<xsl:choose>
			<xsl:when test="b:SourceType = 'ConferenceProceedings'">
				<xsl:text> Di dalam: </xsl:text>
				<xsl:value-of select="b:ConferenceName"/>
				<xsl:text>.</xsl:text>
				<xsl:if test="normalize-space(b:Comments) != ''">
					<xsl:text> </xsl:text>
					<xsl:value-of select="b:Comments"/>
					<xsl:text>.</xsl:text>
				</xsl:if>
				<xsl:if test="normalize-space(b:City) != '' and normalize-space(b:Publisher) != ''">
					<xsl:text> </xsl:text>
					<xsl:value-of select="b:City"/>
					<xsl:text>: </xsl:text>
					<xsl:value-of select="b:Publisher"/>
					<xsl:text>.</xsl:text>
				</xsl:if>
				<xsl:if test="normalize-space(b:Pages) != ''">
					<xsl:text> hlm </xsl:text>
					<xsl:value-of select="b:Pages"/>
					<xsl:text>.</xsl:text>
				</xsl:if>
			</xsl:when>
			<xsl:when test="b:SourceType = 'Book'">
				<xsl:if test="normalize-space(b:Edition) != ''">
					<xsl:text> Ed </xsl:text>
					<xsl:value-of select="b:Edition"/>
					<xsl:text>.</xsl:text>
				</xsl:if>
				<xsl:if test="normalize-space(b:City) != ''">
					<xsl:text> </xsl:text>
					<xsl:value-of select="b:City"/>
					<xsl:text>: </xsl:text>
					<xsl:value-of select="b:Publisher"/>
					<xsl:text>.</xsl:text>
				</xsl:if>
			</xsl:when>
			<xsl:otherwise>
				<xsl:text> </xsl:text>
				<xsl:value-of select="b:JournalName"/>
				<xsl:text>. </xsl:text>
				<xsl:value-of select="b:Volume"/>
				<xsl:if test="normalize-space(b:Issue) != ''">
					<xsl:text>(</xsl:text>
					<xsl:value-of select="b:Issue"/>
					<xsl:text>)</xsl:text>
				</xsl:if>
				<xsl:text>:</xsl:text>
				<xsl:value-of select="b:Pages"/>
				<xsl:text>.</xsl:text>
			</xsl:otherwise>
		</xsl:choose>
		<xsl:variable name="doi">
			<xsl:call-template name="doi-of"/>
		</xsl:variable>
		<xsl:if test="normalize-space($doi) != ''">
			<xsl:text> doi:</xsl:text>
			<xsl:value-of select="normalize-space($doi)"/>
			<xsl:text>.</xsl:text>
		</xsl:if>
	</xsl:template>

	<xsl:template name="Bibliography">
		<html>
			<head>
				<style>
					p.MsoBibliography, li.MsoBibliography, div.MsoBibliography
				</style>
			</head>
			<body>
				<xsl:for-each select="b:Bibliography/b:Source | b:Bibliography/b:Sources/b:Source">
					<xsl:sort select="b:Author/b:Author/b:NameList/b:Person[1]/b:Last"/>
					<xsl:sort select="b:Author/b:Author/b:NameList/b:Person[1]/b:First"/>
					<xsl:sort select="b:Year"/>
					<p class="MsoBibliography">
						<xsl:call-template name="format-source"/>
					</p>
				</xsl:for-each>
			</body>
		</html>
	</xsl:template>

	<xsl:template name="one-citation">
		<xsl:variable name="src" select="b:Source"/>
		<xsl:variable name="noAuthor" select="b:NoAuthor or b:Source/b:NoAuthor"/>
		<xsl:if test="not($noAuthor)">
			<xsl:for-each select="$src">
				<xsl:call-template name="cite-authors"/>
			</xsl:for-each>
			<xsl:text> </xsl:text>
		</xsl:if>
		<xsl:value-of select="$src/b:Year"/>
	</xsl:template>

	<xsl:template name="Citation">
		<html>
			<body>
				<xsl:for-each select="b:Citation/b:Citation | b:Citation[b:Source]">
					<xsl:if test="b:FirstAuthor or (not(b:FirstAuthor) and not(b:LastAuthor) and position()=1)">
						<xsl:text>(</xsl:text>
					</xsl:if>
					<xsl:call-template name="one-citation"/>
					<xsl:choose>
						<xsl:when test="b:LastAuthor or (not(b:FirstAuthor) and not(b:LastAuthor) and position()=last())">
							<xsl:text>)</xsl:text>
						</xsl:when>
						<xsl:otherwise>
							<xsl:text>; </xsl:text>
						</xsl:otherwise>
					</xsl:choose>
				</xsl:for-each>
			</body>
		</html>
	</xsl:template>
</xsl:stylesheet>
