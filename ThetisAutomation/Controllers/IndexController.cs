using Microsoft.AspNetCore.Mvc;
using System.Reflection;
using ThetisAutomation.Models;
using ThetisAutomation.Service;

namespace ThetisAutomation.Controllers
{
    public class IndexController : Controller
    {
        private readonly XmlGenerationService _xmlGenerationService;
        public IndexController(XmlGenerationService xmlGenerationService)
        {
            _xmlGenerationService = xmlGenerationService;
        }

        [HttpGet]
        public IActionResult Index()
        {
            return View();
        }

        [HttpPost]
        public async Task<IActionResult> Generate(IndexModel model)
        {
            if (model.ExcelFile == null || model.ExcelFile.Length == 0)
            {
                ModelState.AddModelError(nameof(model.ExcelFile), "Please upload an Excel file.");
                return View("Index", model);
            }

            try
            {
                var result = await _xmlGenerationService.GenerateAsync(model);
                return View("PythonXmlResult",result);
            }
            catch (Exception ex)
            {
                ModelState.AddModelError("", ex.Message);
                return View("Index", model);
            }
        }

        [HttpGet]
        public IActionResult DownloadExcel(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !System.IO.File.Exists(path))
                return NotFound();

            var bytes = System.IO.File.ReadAllBytes(path);
            var fileName = Path.GetFileName(path);
            return File(bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                fileName);
        }

        [HttpGet]
        public IActionResult DownloadXml(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !System.IO.File.Exists(path))
                return NotFound();

            var bytes = System.IO.File.ReadAllBytes(path);
            var fileName = Path.GetFileName(path);
            return File(bytes, "application/xml", fileName);
        }
    }
}
