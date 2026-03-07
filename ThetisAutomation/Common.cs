using System.Text.Json;

namespace ThetisAutomation
{
    public static class Common
    {
        public static async Task<string?> UploadFileToGeminiAsync(HttpClient hc, string apiKey, byte[] fileBytes, string mimeType)
        {
            string uploadUrl = $"https://generativelanguage.googleapis.com/upload/v1beta/files?uploadType=media&key={apiKey}";

            using var request = new HttpRequestMessage(HttpMethod.Post, uploadUrl);
            request.Headers.Add("X-Goog-Upload-Protocol", "raw");
            request.Headers.Add("X-Goog-Upload-Command", "start, upload, finalize");
            request.Headers.Add("X-Goog-Upload-Header-Content-Type", mimeType);
            request.Headers.Add("X-Goog-Upload-Header-Content-Length", fileBytes.Length.ToString());

            var content = new ByteArrayContent(fileBytes);
            content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue(mimeType);
            request.Content = content;

            var response = await hc.SendAsync(request);
            string responseJson = await response.Content.ReadAsStringAsync();

            if (!response.IsSuccessStatusCode)
            {
                Console.WriteLine($"Error: File upload failed with status {response.StatusCode} for MIME {mimeType}");
                Console.WriteLine(responseJson);
                return null;
            }

            using var doc = JsonDocument.Parse(responseJson);
            return doc.RootElement.GetProperty("file").GetProperty("uri").GetString();
        }
    }
}
