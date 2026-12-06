using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System;
using System.IO;
namespace NPOI_Study_Dajeong

{
    internal class NPOI_Study_02 // 액셀의 값 읽어어서 콘솔에 출력하기 | 참고 : https://mintchobab.tistory.com/44

    {
        static void Main(string[] args)
        {
            string filePath = @"..\..\..\excel.xlsx"; // 경로 가져오기 

            using (FileStream fileStream = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                IWorkbook workbook = new XSSFWorkbook(fileStream);  // 미리 파일 담을 그릇 만들기 
                
                ISheet sheet = workbook.GetSheetAt(0); // 첫번재 시트 가져오기  

                for(int rowIndex = 1; rowIndex <= sheet.LastRowNum; rowIndex++) // 모든 행 순회(가장 첫번째인 해더 제외)
                {
                    IRow currentRow = sheet.GetRow(rowIndex); // 현재 행 저장하기 

                    if(currentRow != null ) // 비엇으면 건너뛰기
                    {
                        for (int columnIndex = 0; columnIndex < currentRow.LastCellNum; columnIndex++) // 열을 현재 행의 셀만큼 순회
                        {
                            ICell cell = currentRow.GetCell(columnIndex); // 현재 행의 현재 열의 셀 저장

                            Console.Write(cell?.ToString() + "\t"); // 텍스트 쓰기 + 탭
                        }
                    }
                    Console.WriteLine();
                }
            }
        }
    }
}
