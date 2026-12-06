using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System;
using System.IO;
namespace NPOI_Study_Dajeong

{
    internal class NPOI_Study_01 // 코드로 액셀 값 변경 및 저장 | 참고 : https://docko.tistory.com/620#google_vignette
    {
        static void Main1(string[] args)
        {
            XSSFWorkbook workbook = new XSSFWorkbook(); // 새 파일 생성하기 

            ISheet sheet = workbook.CreateSheet("시트1"); // 새 시트 생성하기

            string[] header = {"몬스터 종류", "공격력", "HP"}; // 데이터 설정하기 
            IRow hRow = sheet.CreateRow(0); // 엑셀의 맨 첫번째 줄을 만들기(0번) - 행만들기
            for (int i = 0; i < header.Length; i++) // 행에 한 셀씩 값 집어넣기(header.Length = 3)
            {
                ICell hCell = hRow.CreateCell(i); // 셀 생성
                hCell.SetCellValue(header[i]); // 셀에 값 넣기 
            }

            object[,] datas = // 데이터 설정하기 
            {
                {"슬라임", 25, 100 }, //0
                {"고블린", 50, 250 }, //1
                {"웨어울프", 75, 300 } // 2
            };
            for (int RowIndex = 0; RowIndex < datas.GetLength(0); RowIndex++) // 세로줄만큼 = 3 | GetLength는 2차원 이상 배열
            {
                IRow dRow = sheet.CreateRow(RowIndex + 1); // 0번 건너뛰고 1번부터 생성 줄 만들기 
                
                for (int ChellIndex = 0; ChellIndex < datas.GetLength(1); ChellIndex++) // 가로만큼 = 3 
                {
                    object value = datas[RowIndex, ChellIndex]; // 현재 생성할 값 value 넣기
                    ICell dCell = dRow.CreateCell(ChellIndex); // 셀 생성하기

                    if (value is double || value is int) // 더블과 인트라면
                                                         // => 정수의 경우 C#에서 double말고 int로 인식하기
                                                         // 때문에 else로 넘어가 문자로 반환될 수도 있음
                    {
                        dCell.SetCellValue(Convert.ToDouble(value)); // 셀에 값 넣기 | Convert.ToDouble(value)
                                                                      // => object 상자 안에 int가 들었든, float이 들었든,
                                                                      // 원래 double이 들었든 알맹이의 실제 타입을 알아서 확인한 뒤
                                                                      // 25.0처럼 double로 번역해서 꺼내준다.
                    }
                    else
                    {
                        dCell.SetCellValue(value.ToString());
                    }
                }
            }
            string excelFilePath = @"..\..\..\excel.xlsx"; 
            using (FileStream fs = new FileStream(excelFilePath, FileMode.Create, FileAccess.Write))
            {
                workbook.Write(fs);
            }
        }
    }
}
