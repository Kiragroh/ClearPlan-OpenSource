"""Builds ClearPlanSchedule.rdl from appointments.sql, so that report and connector use the same query."""
from pathlib import Path
from xml.sax.saxutils import escape

HERE = Path(__file__).resolve().parent
COLUMNS = ("PatientId", "Start", "Machine")


def textbox(name, value, output):
    # The CSV renderer takes the column name from DataElementName of the detail cell.
    return f"""<TablixCell><CellContents><Textbox Name="{name}"><CanGrow>true</CanGrow><KeepTogether>true</KeepTogether>
<Paragraphs><Paragraph><TextRuns><TextRun><Value>{value}</Value><Style /></TextRun></TextRuns><Style /></Paragraph></Paragraphs>
{output}<Style><Border><Style>Solid</Style><Color>LightGrey</Color></Border></Style></Textbox></CellContents></TablixCell>"""


def build():
    query = (HERE / "appointments.sql").read_text(encoding="utf-8").strip()
    fields = "\n".join(f'<Field Name="{c}"><DataField>{c}</DataField><rd:TypeName>System.String</rd:TypeName></Field>' for c in COLUMNS)
    head = "\n".join(textbox("Header" + c, c, "<DataElementOutput>NoOutput</DataElementOutput>\n") for c in COLUMNS)
    body = "\n".join(textbox(c, f"=Fields!{c}.Value", f"<DataElementName>{c}</DataElementName>\n<DataElementOutput>Output</DataElementOutput>\n") for c in COLUMNS)
    return f"""<?xml version="1.0" encoding="utf-8"?>
<Report xmlns:rd="http://schemas.microsoft.com/SQLServer/reporting/reportdesigner" xmlns="http://schemas.microsoft.com/sqlserver/reporting/2010/01/reportdefinition">
<Description>Upcoming appointments on treatment machines for the ClearPlan appointment rule. Export as CSV.</Description>
<AutoRefresh>0</AutoRefresh>
<DataSources><DataSource Name="AriaDatabase"><DataSourceReference>/VarianTemplate/Data Sources/VARIAN</DataSourceReference><rd:SecurityType>None</rd:SecurityType></DataSource></DataSources>
<DataSets><DataSet Name="Appointments"><Query><DataSourceName>AriaDatabase</DataSourceName>
<QueryParameters><QueryParameter Name="@DaysAhead"><Value>=Parameters!DaysAhead.Value</Value></QueryParameter></QueryParameters>
<CommandText>{escape(query)}</CommandText><Timeout>60</Timeout></Query>
<Fields>
{fields}
</Fields></DataSet></DataSets>
<ReportSections><ReportSection><Body><ReportItems><Tablix Name="Schedule"><TablixBody>
<TablixColumns>{"<TablixColumn><Width>5cm</Width></TablixColumn>" * len(COLUMNS)}</TablixColumns>
<TablixRows><TablixRow><Height>0.6cm</Height><TablixCells>
{head}
</TablixCells></TablixRow><TablixRow><Height>0.6cm</Height><TablixCells>
{body}
</TablixCells></TablixRow></TablixRows></TablixBody>
<TablixColumnHierarchy><TablixMembers>{"<TablixMember />" * len(COLUMNS)}</TablixMembers></TablixColumnHierarchy>
<TablixRowHierarchy><TablixMembers><TablixMember><KeepWithGroup>After</KeepWithGroup><RepeatOnNewPage>true</RepeatOnNewPage></TablixMember><TablixMember><Group Name="Details" /></TablixMember></TablixMembers></TablixRowHierarchy>
<DataSetName>Appointments</DataSetName><Height>1.2cm</Height><Width>15cm</Width><Style /></Tablix></ReportItems>
<Height>1.2cm</Height><Style /></Body><Width>15cm</Width>
<Page><PageHeight>29.7cm</PageHeight><PageWidth>21cm</PageWidth><LeftMargin>2cm</LeftMargin><RightMargin>2cm</RightMargin><TopMargin>2cm</TopMargin><BottomMargin>2cm</BottomMargin><Style /></Page></ReportSection></ReportSections>
<ReportParameters><ReportParameter Name="DaysAhead"><DataType>Integer</DataType><DefaultValue><Values><Value>30</Value></Values></DefaultValue><Prompt>Days ahead</Prompt></ReportParameter></ReportParameters>
<Language>en-US</Language><ConsumeContainerWhitespace>true</ConsumeContainerWhitespace><rd:ReportUnitType>Cm</rd:ReportUnitType>
</Report>
"""


if __name__ == "__main__":
    (HERE / "ClearPlanSchedule.rdl").write_text(build(), encoding="utf-8", newline="\n")
