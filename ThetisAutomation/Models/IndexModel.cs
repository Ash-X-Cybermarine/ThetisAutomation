namespace ThetisAutomation.Models
{
    public class IndexModel
    {
        public IFormFile ExcelFile { get; set; } = default!;

        public string ShipImo { get; set; } = "";
        public string ShipType { get; set; } = "";
        public string CargoFieldCode { get; set; } = "";
        public string PassengerCargoFieldCode { get; set; } = "";
        public string CargoMassFieldCode { get; set; } = "";

        // Optional: if you still want UI control over these
        public string SheetName { get; set; } = "Sheet1";
        public string OutputBaseName { get; set; } = "Voyage_Emissions";

        // Fuel codes only, since columns are fixed in Python
        public string HfoThetisCode { get; set; } = "HFO";
        public string MgoThetisCode { get; set; } = "MDO";

        public IndexModel() { }
    }
}
