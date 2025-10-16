namespace AccountingReports.Reports
{
    internal interface IReport
    {
        public void Open();
        public void Generate(string remessa);
    }
}
