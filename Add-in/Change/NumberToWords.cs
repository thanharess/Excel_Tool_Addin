using System;
using System.Text;

namespace ExcelTool2016.Change
{
    public static class NumberToWords
    {
        private static readonly string[] ChuSo =
        {
            "không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"
        };

        // Cụm 3 số tính từ phải sang trái:
        // 0: đơn vị (""), 1: nghìn, 2: triệu, 3: tỷ
        private static readonly string[] DonViCoBan = { "", "nghìn", "triệu", "tỷ" };

        public static string ConvertToText(
            decimal number,
            bool appendCurrency = true,
            bool useLinhInsteadOfLe = false)
        {
            if (number == 0)
                return appendCurrency ? "Không đồng chẵn" : "Không";

            bool isNegative = number < 0;
            decimal absNumber = Math.Abs(Math.Round(number, 0, MidpointRounding.AwayFromZero));

            string result = ReadInteger(absNumber, useLinhInsteadOfLe);

            if (isNegative)
                result = "Âm " + result;

            if (!string.IsNullOrEmpty(result))
                result = char.ToUpper(result[0]) + result.Substring(1);

            if (appendCurrency)
                result += " đồng chẵn";

            return result;
        }

        private static string ReadInteger(decimal number, bool useLinh)
        {
            if (number == 0)
                return "không";

            string s = number.ToString("0");
            int pad = (3 - (s.Length % 3)) % 3;
            s = new string('0', pad) + s;

            int numBlocks = s.Length / 3;
            string result = "";

            for (int i = 0; i < numBlocks; i++)
            {
                int block = int.Parse(s.Substring(i * 3, 3));
                int blockIndexFromRight = numBlocks - 1 - i;
                bool hasLeadingBlock = !string.IsNullOrEmpty(result);

                if (block > 0)
                {
                    string blockText = Read3Digits(block, hasLeadingBlock, useLinh);
                    string unitText = GetUnitName(blockIndexFromRight);

                    result += " " + blockText + (string.IsNullOrEmpty(unitText) ? "" : " " + unitText);
                }
                else if (blockIndexFromRight == 3 && hasLeadingBlock)
                {
                    result += " tỷ";
                }
            }

            return result.Trim();
        }

        private static string GetUnitName(int blockIndexFromRight)
        {
            if (blockIndexFromRight < DonViCoBan.Length)
                return DonViCoBan[blockIndexFromRight];

            // Các lớp trên tỷ: 4 -> nghìn tỷ, 5 -> triệu tỷ, 6 -> tỷ tỷ...
            int tyOffset = blockIndexFromRight - 3;
            int subIndex = tyOffset % 3;

            string prefix = "";
            if (subIndex == 1)
                prefix = "nghìn ";
            else if (subIndex == 2)
                prefix = "triệu ";

            int tyCount = (tyOffset + 2) / 3;
            var sb = new StringBuilder(prefix);
            for (int j = 0; j < tyCount; j++)
            {
                sb.Append("tỷ");
            }

            return sb.ToString().Trim();
        }

        private static string Read3Digits(int number, bool hasLeadingBlock, bool useLinh)
        {
            int tram = number / 100;
            int chuc = (number % 100) / 10;
            int donVi = number % 10;

            string zeroConnector = useLinh ? "linh" : "lẻ";
            string result = "";

            if (tram > 0)
            {
                result += ChuSo[tram] + " trăm";
            }
            else if (hasLeadingBlock && (chuc > 0 || donVi > 0))
            {
                result += "không trăm";
            }

            if (chuc > 1)
            {
                result += " " + ChuSo[chuc] + " mươi";
                if (donVi == 1) result += " mốt";
                else if (donVi == 4) result += " tư";
                else if (donVi == 5) result += " lăm";
                else if (donVi > 0) result += " " + ChuSo[donVi];
            }
            else if (chuc == 1)
            {
                result += " mười";
                if (donVi == 5) result += " lăm";
                else if (donVi > 0) result += " " + ChuSo[donVi];
            }
            else
            {
                if (donVi > 0)
                {
                    if (tram > 0 || hasLeadingBlock)
                        result += " " + zeroConnector;

                    result += " " + ChuSo[donVi];
                }
            }

            return result.Trim();
        }
    }
}