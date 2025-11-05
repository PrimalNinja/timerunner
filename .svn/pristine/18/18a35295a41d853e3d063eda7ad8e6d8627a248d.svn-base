<!-- Copyright (c) 2010 Timerunner.  All rights reserved. -->

<?xml version="1.0" encoding="iso-8859-1"?><!-- DWXMLSource="export.xml" -->
<!DOCTYPE xsl:stylesheet  [
	<!ENTITY nbsp   "&#160;">
	<!ENTITY copy   "&#169;">
	<!ENTITY reg    "&#174;">
	<!ENTITY trade  "&#8482;">
	<!ENTITY mdash  "&#8212;">
	<!ENTITY ldquo  "&#8220;">
	<!ENTITY rdquo  "&#8221;"> 
	<!ENTITY pound  "&#163;">
	<!ENTITY yen    "&#165;">
	<!ENTITY euro   "&#8364;">
]>
<xsl:stylesheet version="1.0" xmlns:xsl="http://www.w3.org/1999/XSL/Transform">
<xsl:output method="html" encoding="iso-8859-1"/>
<xsl:template match="/">
<head>
	<title>TimeRunner Detailed Report</title>
	<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
	<link rel="stylesheet" href="style/tr_report.css" type="text/css" />
</head>
<body bgcolor="#5a5a5a">
<script type="text/javascript">
var m_names = new Array("January", "February", "March", 
"April", "May", "June", "July", "August", "September", 
"October", "November", "December");

var d = new Date();
var curr_date = d.getDate();
var sup = "";
if (curr_date == 1 || curr_date == 21 || curr_date ==31)
   {
   sup = "st";
   }
else if (curr_date == 2 || curr_date == 22)
   {
   sup = "nd";
   }
else if (curr_date == 3 || curr_date == 23)
   {
   sup = "rd";
   }
else
   {
   sup = "th";
   }

var curr_month = d.getMonth();
var curr_year = d.getFullYear();
</script>

	<table width="100%" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<td width="15" nowrap="nowrap">&nbsp;</td>
			<td height="60" colspan="2" class="title" nowrap="nowrap"><br />
			  TIMERUNNER DETAILED REPORT </td>
			<td width="100%">&nbsp;</td>
		</tr>
		<tr bgcolor="#ffffff">
			<td colspan="4"><img src="mm_spacer.gif" alt="" width="1" height="1" border="0" /></td>
		</tr>
		<tr bgcolor="#b4b4b4">
			<td width="15" nowrap="nowrap">&nbsp;</td>
			<td colspan="2"><div align="right"><span class="pageName">Company name: <b><xsl:value-of select="jmf-tr/payload/companyname"/></b></span></div></td>
			<td width="100%">&nbsp;</td>
		</tr>
		<tr bgcolor="#b4b4b4">
			<td width="15" nowrap="nowrap">&nbsp;</td>
			<td colspan="2"><div align="right"><span class="pageName">User name: <b><xsl:value-of select="jmf-tr/payload/username"/></b></span></div></td>
			<td width="100%">&nbsp;</td>
		</tr>
		<tr bgcolor="#ffffff">
			<td colspan="4"><img src="mm_spacer.gif" alt="" width="1" height="1" border="0" /></td>
		</tr>
		<tr bgcolor="#ffffff">
			<td valign="top" width="15"><img src="mm_spacer.gif" alt="" width="15" height="1" border="0" /></td>
			<td valign="top" width="35"><img src="mm_spacer.gif" alt="" width="35" height="1" border="0" /></td>
			<td width="710" valign="top"><br />
				<xsl:for-each select="jmf-tr/payload/projects/project">
					<table border="0" cellspacing="0" cellpadding="2" width="750" align="center">
						<tr>
							<td class="pageName"><xsl:value-of select="../../projecttitle"/>&nbsp;name:&nbsp;&nbsp;<xsl:value-of select="projectname"/>&nbsp;-&nbsp;Time spent:&nbsp;<xsl:value-of select="projecttimespent"/></td>
						</tr>
					</table>
					<xsl:for-each select="tasks/task">
						<table width="710" cellpadding="2" cellspacing="1" border="0" id="calendar" align="center">
							<tr>
								<td colspan="7" class="subHeader"><xsl:value-of select="../../../../tasktitle"/>&nbsp;name:&nbsp;&nbsp;<xsl:value-of select="taskname"/>&nbsp;-&nbsp;Time spent:&nbsp;<xsl:value-of select="tasktimespent"/></td>
							</tr>
							<xsl:for-each select="activities/activity">
								<tr bgcolor="#5a5a5a">
									<td width="15%" align="left" class="bodyText">&nbsp;Activity name:</td>
									<td width="60%" colspan="5" align="left" class="bodyText">&nbsp;<b><xsl:value-of select="activityname"/></b><br/><xsl:value-of select="activitycategories"/><xsl:value-of select="activitynotes"/></td>
									<td width="25%" colspan="1" align="left" class="bodyText">&nbsp;Activity time spent:&nbsp;<b><xsl:value-of select="activitytimespent"/></b></td>
								</tr>
								<xsl:for-each select="activityperiods/activityperiod">
									<tr bgcolor="#b4b4b4" >
										<td valign="top" align="center" class="bodyText2">&nbsp;</td>
										<td width="48%" colspan="3" align="left" valign="top" class="bodyText2">&nbsp;Activity period time spent:&nbsp;<b><xsl:value-of select="activityperiodtimespent"/></b></td>
										<td width="48%" colspan="3" align="left" valign="top" class="bodyText2">&nbsp;Date / time period occured:&nbsp;<b><xsl:value-of select="activityperioddate"/></b></td>
									</tr>
								</xsl:for-each>	
							</xsl:for-each>	
						</table>
					</xsl:for-each>
					<br/><br/>
				</xsl:for-each>	
			</td>
		</tr>
	</table>
	<table>
		<tr>
			<td colspan="2" valign="top" class="calendarText" width="710" align="center">Generated&nbsp;by&nbsp;TimeRunner.&nbsp;&nbsp;<br/><br/>Copyright&nbsp;&copy;&nbsp;<script>document.write(curr_year);</script>&nbsp;TimeRunner.&nbsp;&nbsp;All&nbsp;rights&nbsp;reserved.</td>
		</tr>
	</table>
	<br/>
</body>
</xsl:template>
</xsl:stylesheet>