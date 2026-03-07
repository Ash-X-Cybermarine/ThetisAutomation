using System.Text.Json.Serialization;

namespace ThetisAutomation.Models
{
    public class PythonXmlResult
    {
        public PythonXmlResult() { }

        [JsonPropertyName("success")]
        public bool Success { get; set; }

        [JsonPropertyName("message")]
        public string Message { get; set; } = "";

        [JsonPropertyName("traceback")]
        public string Traceback { get; set; } = "";

        [JsonPropertyName("processed_excel")]
        public string ProcessedExcel { get; set; } = "";

        [JsonPropertyName("files")]
        public List<string> Files { get; set; } = new();
    }
}
