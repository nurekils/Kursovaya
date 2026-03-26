using ClosedXML.Excel;
using System;
using System.Windows.Forms;

namespace IntervalCalculator
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            this.res.Click += new EventHandler(this.res_Click);
            this.clear.Click += new EventHandler(this.clear_Click);
            this.comboOperand.SelectedIndexChanged += new EventHandler(this.comboOperand_SelectedIndexChanged);
        }

        private void res_Click(object sender, EventArgs e)
        {
            double number1 = 0, number2 = 0, lowerLim1 = 0, upperLim1 = 0, lowerLim2 = 0, upperLim2 = 0;
            double resultNum = 0, lowerResult = 0, upperResult = 0;

            // Парсим только видимые элементы и проверяем ввод
            if (!TryParseInput(numberBox1, out number1, "Invalid Number 1") ||
                !TryParseInput(numberBox2, out number2, "Invalid Number 2") ||
                !TryParseInput(lowerLimInter1box, out lowerLim1, "Invalid Lower Limit 1") ||
                !TryParseInput(upperLimInter1box, out upperLim1, "Invalid Upper Limit 1") ||
                !TryParseInput(lowerLimInter2box, out lowerLim2, "Invalid Lower Limit 2") ||
                !TryParseInput(upperLimInter2box, out upperLim2, "Invalid Upper Limit 2"))
            {
                return;
            }

            // Выполнение вычислений в зависимости от выбранного операнда
            switch (comboOperand.Text)
            {
                case "Number-Number":
                    HandleNumberNumberCalculation(number1, number2);
                    break;

                case "Interval-Number":
                    HandleIntervalNumberCalculation(number1, lowerLim1, upperLim1);
                    break;

                case "Interval-Interval":
                    HandleIntervalIntervalCalculation(lowerLim1, upperLim1, lowerLim2, upperLim2);
                    break;
            }

            // Сохраняем результаты в Excel
            SaveResultsToExcel(resultNum, lowerResult, upperResult);
        }

        private bool TryParseInput(TextBox inputBox, out double result, string errorMessage)
        {
            result = 0;
            if (inputBox.Visible && !double.TryParse(inputBox.Text, out result))
            {
                MessageBox.Show(errorMessage);
                return false;
            }
            return true;
        }

        private void HandleNumberNumberCalculation(double number1, double number2)
        {
            numRes.Visible = true;
            lowerRes.Visible = false;
            upperRes.Visible = false;

            double resultNum = 0;
            switch (comboOperator.Text)
            {
                case "+":
                    resultNum = number1 + number2;
                    break;
                case "-":
                    resultNum = number1 - number2;
                    break;
                case "*":
                    resultNum = number1 * number2;
                    break;
                case "/":
                    if (number2 != 0)
                        resultNum = number1 / number2;
                    else
                        MessageBox.Show("Cannot divide by zero");
                    break;
            }
            numRes.Text = resultNum.ToString();
        }

        private void HandleIntervalNumberCalculation(double number1, double lowerLim1, double upperLim1)
        {
            numberBox2.Visible = false;
            lowerLimInter1box.Visible = true;
            upperLimInter1box.Visible = true;
            lowerLimInter2box.Visible = false;
            upperLimInter2box.Visible = false;
            numRes.Visible = true;
            lowerRes.Visible = true;
            upperRes.Visible = true;

            double lowerResult = 0, upperResult = 0;
            switch (comboOperator.Text)
            {
                case "+":
                    lowerResult = lowerLim1 + number1;
                    upperResult = upperLim1 + number1;
                    break;
                case "-":
                    lowerResult = lowerLim1 - number1;
                    upperResult = upperLim1 - number1;
                    break;
                case "*":
                    lowerResult = Math.Min(lowerLim1 * number1, upperLim1 * number1);
                    upperResult = Math.Max(lowerLim1 * number1, upperLim1 * number1);
                    break;
                case "/":
                    if (number1 != 0)
                    {
                        lowerResult = Math.Min(lowerLim1 / number1, upperLim1 / number1);
                        upperResult = Math.Max(lowerLim1 / number1, upperLim1 / number1);
                    }
                    else
                        MessageBox.Show("Cannot divide by zero");
                    break;
            }
            lowerRes.Text = lowerResult.ToString();
            upperRes.Text = upperResult.ToString();
        }

        private void HandleIntervalIntervalCalculation(double lowerLim1, double upperLim1, double lowerLim2, double upperLim2)
        {
            numberBox1.Visible = false;
            numberBox2.Visible = false;
            numRes.Visible = false;
            lowerRes.Visible = true;
            upperRes.Visible = true;

            double lowerResult = 0, upperResult = 0;
            switch (comboOperator.Text)
            {
                case "+":
                    lowerResult = lowerLim1 + lowerLim2;
                    upperResult = upperLim1 + upperLim2;
                    break;
                case "-":
                    lowerResult = lowerLim1 - lowerLim2;
                    upperResult = upperLim1 - upperLim2;
                    break;
                case "*":
                    lowerResult = Math.Min(lowerLim1 * lowerLim2, upperLim1 * upperLim2);
                    upperResult = Math.Max(lowerLim1 * lowerLim2, upperLim1 * upperLim2);
                    break;
                case "/":
                    if (lowerLim2 != 0 && upperLim2 != 0)
                    {
                        lowerResult = Math.Min(lowerLim1 / lowerLim2, upperLim1 / upperLim2);
                        upperResult = Math.Max(lowerLim1 / lowerLim2, upperLim1 / upperLim2);
                    }
                    else
                        MessageBox.Show("Cannot divide by zero");
                    break;
            }
            lowerRes.Text = lowerResult.ToString();
            upperRes.Text = upperResult.ToString();
        }

        private void SaveResultsToExcel(double resultNum, double lowerResult, double upperResult)
        {
            try
            {
                using (var workbook = new XLWorkbook())
                {
                    var worksheet = workbook.AddWorksheet("Report");

                    worksheet.Cell(1, 1).Value = "Number 1";
                    worksheet.Cell(1, 2).Value = "Number 2";
                    worksheet.Cell(1, 3).Value = "Lower Limit 1";
                    worksheet.Cell(1, 4).Value = "Upper Limit 1";
                    worksheet.Cell(1, 5).Value = "Lower Limit 2";
                    worksheet.Cell(1, 6).Value = "Upper Limit 2";
                    worksheet.Cell(1, 7).Value = "Operation";
                    worksheet.Cell(1, 8).Value = "Operand";
                    worksheet.Cell(1, 9).Value = "Number Result";
                    worksheet.Cell(1, 10).Value = "Lower Limit Result";
                    worksheet.Cell(1, 11).Value = "Upper Limit Result";

                    worksheet.Cell(2, 1).Value = numberBox1.Text;
                    worksheet.Cell(2, 2).Value = numberBox2.Text;
                    worksheet.Cell(2, 3).Value = lowerLimInter1box.Text;
                    worksheet.Cell(2, 4).Value = upperLimInter1box.Text;
                    worksheet.Cell(2, 5).Value = lowerLimInter2box.Text;
                    worksheet.Cell(2, 6).Value = upperLimInter2box.Text;
                    worksheet.Cell(2, 7).Value = comboOperator.Text;
                    worksheet.Cell(2, 8).Value = comboOperand.Text;
                    worksheet.Cell(2, 9).Value = numRes.Text;
                    worksheet.Cell(2, 10).Value = lowerRes.Text;
                    worksheet.Cell(2, 11).Value = upperRes.Text;

                    string filePath = @"C:\Users\Администратор\Desktop\reports\Report.xlsx";
                    workbook.SaveAs(filePath);
                }

                MessageBox.Show($"Report saved successfully to {@"C:\Users\Администратор\Desktop\reports\Report.xlsx"}");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving the report: {ex.Message}");
            }
        }

        private void clear_Click(object sender, EventArgs e)
        {
            numberBox1.Clear();
            numberBox2.Clear();
            lowerLimInter1box.Clear();
            upperLimInter1box.Clear();
            lowerLimInter2box.Clear();
            upperLimInter2box.Clear();
            numRes.Text = "-";
            lowerRes.Text = "-";
            upperRes.Text = "-";

            comboOperand.SelectedIndex = 0; // По умолчанию на "Number-Number"
        }

        private void comboOperand_SelectedIndexChanged(object sender, EventArgs e)
        {
            // Скрыть/показать элементы в зависимости от выбранного операнда
            if (comboOperand.Text == "Number-Number")
            {
                numberBox1.Visible = true;
                numberBox2.Visible = true;
                lowerLimInter1box.Visible = false;
                upperLimInter1box.Visible = false;
                lowerLimInter2box.Visible = false;
                upperLimInter2box.Visible = false;
                numRes.Visible = true;
                lowerRes.Visible = false;
                upperRes.Visible = false;
            }
            else if (comboOperand.Text == "Interval-Number")
            {
                numberBox1.Visible = true;
                numberBox2.Visible = false;
                lowerLimInter1box.Visible = true;
                upperLimInter1box.Visible = true;
                lowerLimInter2box.Visible = false;
                upperLimInter2box.Visible = false;
                numRes.Visible = true;
                lowerRes.Visible = true;
                upperRes.Visible = true;
            }
            else if (comboOperand.Text == "Interval-Interval")
            {
                numberBox1.Visible = false;
                numberBox2.Visible = false;
                lowerLimInter1box.Visible = true;
                upperLimInter1box.Visible = true;
                lowerLimInter2box.Visible = true;
                upperLimInter2box.Visible = true;
                numRes.Visible = false;
                lowerRes.Visible = true;
                upperRes.Visible = true;
            }
        }
        private void Form1_Load(object sender, EventArgs e)
        {

        }
    }
}
