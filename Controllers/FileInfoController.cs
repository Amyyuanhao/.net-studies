using Advacnde.WebApp.Models;
using Advacnde.WebApp.Utility;
using Advanced.Common;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Logging;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.Util;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace Advacnde.WebApp.Controllers
{
    public class FileInfoController : Controller
    {
        private readonly ILogger<FileInfoController> _logger;

        public FileInfoController(ILogger<FileInfoController> logger)
        {
            _logger = logger;
        }


        public IActionResult Index()
        {
            return View();
        }

        /// <summary>
        /// 导出Excel
        /// </summary>
        /// <param name="id"></param>
        public FileResult ImportFile(int id)
        {
            #region 准备数据 
            List<object> objlist = new List<object>();
            for (int i = 0; i < 100; i++)
            {
                objlist.Add(new UserInfo()
                {
                    UserId = i + 1,
                    UserName = $"名称-{i}",
                    Age = i + i + 1,
                    UserType = i + 1,
                    Description = $"描述_描述_描述_描述_描述_描述_描述_描述_描述_描述_{i}"
                });
            }
            List<object> Classobjlist = new List<object>();
            for (int i = 0; i < 200; i++)
            {
                Classobjlist.Add(new ClassInfo()
                {
                    UserId = i + 1,
                    UserName = $"名称-{i}",
                    Age = i + i + 1,
                    UserType = i + 1,
                    Description1 = $"描述_描述_描述_描述_描述_描述_描述_描述_描述_描述_{i}",
                    Description2 = $"描述_描述_描述_描述_描述_描述_描述_描述_描述_描述_{i}",
                    Description3 = $"描述_描述_描述_描述_描述_描述_描述_描述_描述_描述_{i}",
                    Description4 = $"描述_描述_描述_描述_描述_描述_描述_描述_描述_描述_{i}"
                });
            }
            var list = new List<ExcelDataResource>()
                    {
                         new ExcelDataResource(){
                                SheetName="页签1",
                                TitleIndex=1,
                                DataRowResource=objlist
                         },
                         new ExcelDataResource(){
                                SheetName="页签2",
                                TitleIndex=1,
                                DataRowResource=Classobjlist
                         }
                    };
            #endregion

            byte[] bookbyte = ExcelOperationHelper.ExcelToByte(list);
            return File(bookbyte, "application/ms-excel", "list.xls");
        }


        /// <summary>
        /// 文件导入
        /// </summary>
        /// <param name="id"></param>
        public IActionResult ImportExcel()
        {
            //获取上传的Excel文件
            IFormFile File = Request.Form.Files["file"];
            if (File.Length > 0)
            {
                string suffixName = Path.GetExtension(File.FileName).ToLower();
                if (suffixName != ".xls" && suffixName != ".xlsx")
                {
                    return Content("请导入文件为Excel格式");
                }
                HSSFWorkbook hSSFWorkbook = new HSSFWorkbook(File.OpenReadStream());
                List<DataTable> datatableList = ExcelOperationHelper.ExcelSteamToDateTable(hSSFWorkbook);
                ViewBag.Info = Newtonsoft.Json.JsonConvert.SerializeObject(datatableList);
            }
            else
            {
                ViewBag.Info = "请上传文件";
            }
            return View();
        }


        /// <summary>
        /// JS导入
        /// </summary>
        /// <returns></returns>
        public IActionResult JsFileView()
        {
            return View();
        }

        /// <summary>
        /// 支持JS上传Excel解析
        /// </summary>
        /// <returns></returns>
        public JsonResult JSImportExcel()
        {
            //获取上传的Excel文件
            IFormFileCollection filecollection = Request.Form.Files;
            if (filecollection!=null&&filecollection.Count()==0)
            {
                return new JsonResult(new
                {
                    Success = false,
                    Message = "请选择文件"
                });
            }
            var file = filecollection[0];//这里只取第一个文件
            string suffixName = Path.GetExtension(file.FileName).ToLower();
            if (suffixName != ".xls" && suffixName != ".xlsx")
            {
                return new JsonResult(new
                {
                    Success = false,
                    Message = "文件格式不对"
                });
            }
            HSSFWorkbook hSSFWorkbook = new HSSFWorkbook(file.OpenReadStream());
            List<DataTable> datatableList = ExcelOperationHelper.ExcelSteamToDateTable(hSSFWorkbook);
            return new JsonResult(new
            {
                Success = true,
                Message = "导入成功",
                Data = Newtonsoft.Json.JsonConvert.SerializeObject(datatableList)
            }); 
        }


    }
}
