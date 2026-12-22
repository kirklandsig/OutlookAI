using System;
using Newtonsoft.Json.Linq;
using OutlookAI.Services.Export;
using Xunit;

namespace OutlookAI.Tests.Services.Export
{
    public class ExcelCellCoercerTests
    {
        // "12,50" is twelve and a half in much of the world, never 1250.
        [Theory]
        [InlineData("1,234", 1234.0)]
        [InlineData("1,234,567.89", 1234567.89)]
        [InlineData("-1,234.5", -1234.5)]
        [InlineData("1250.75", 1250.75)]
        [InlineData("12,50", null)]
        [InlineData("1,23,456", null)]
        [InlineData("1.234,56", null)]
        [InlineData("1,2345", null)]
        public void Coerce_Commas_OnlySeparateThousands(string text, object expected)
        {
            Assert.Equal(expected ?? text, ExcelCellCoercer.Coerce(new JValue(text), ExcelColumnType.Number));
            Assert.Equal(expected ?? text, ExcelCellCoercer.Coerce(new JValue(text), ExcelColumnType.Currency));
            Assert.Equal(expected ?? "$" + text, ExcelCellCoercer.Coerce(new JValue("$" + text), ExcelColumnType.Currency));
        }

        [Fact]
        public void Coerce_TextString_ReturnsRawString()
        {
            var result = ExcelCellCoercer.Coerce(new JValue("hello"), ExcelColumnType.Text);

            Assert.Equal("hello", result);
        }

        [Fact]
        public void Coerce_TextNumber_ReturnsStringifiedNumber()
        {
            var result = ExcelCellCoercer.Coerce(new JValue(42), ExcelColumnType.Text);

            Assert.Equal("42", result);
        }

        [Fact]
        public void Coerce_DateIsoString_ReturnsDateTime()
        {
            var result = Assert.IsType<DateTime>(ExcelCellCoercer.Coerce(new JValue("2026-05-18"), ExcelColumnType.Date));

            Assert.Equal(new DateTime(2026, 5, 18), result.Date);
        }

        [Fact]
        public void Coerce_DateTimeIsoString_ReturnsDateTime()
        {
            var result = Assert.IsType<DateTime>(ExcelCellCoercer.Coerce(new JValue("2026-05-18T14:21:00Z"), ExcelColumnType.DateTime));

            Assert.Equal(2026, result.Year);
            Assert.Equal(5, result.Month);
            Assert.Equal(18, result.Day);
            Assert.Equal(14, result.Hour);
            Assert.Equal(21, result.Minute);
        }

        [Theory]
        [InlineData(ExcelColumnType.Date)]
        [InlineData(ExcelColumnType.DateTime)]
        public void Coerce_DateToken_ReturnsDateTime(ExcelColumnType type)
        {
            var expected = new DateTime(2026, 5, 18, 14, 21, 0, DateTimeKind.Utc);

            var result = Assert.IsType<DateTime>(ExcelCellCoercer.Coerce(new JValue(expected), type));

            Assert.Equal(expected, result);
            Assert.Equal(DateTimeKind.Utc, result.Kind);
        }

        [Fact]
        public void Coerce_DateUnparseable_ReturnsOriginalText()
        {
            var result = ExcelCellCoercer.Coerce(new JValue("yesterday"), ExcelColumnType.Date);

            Assert.Equal("yesterday", result);
        }

        [Fact]
        public void Coerce_NumberRawNumeric_ReturnsDouble()
        {
            var result = ExcelCellCoercer.Coerce(new JValue(12500.5), ExcelColumnType.Number);

            Assert.Equal(12500.5, Assert.IsType<double>(result));
        }

        [Fact]
        public void Coerce_NumberNumericString_ReturnsDouble()
        {
            var result = ExcelCellCoercer.Coerce(new JValue("12500"), ExcelColumnType.Number);

            Assert.Equal(12500.0, Assert.IsType<double>(result));
        }

        [Fact]
        public void Coerce_NumberUnparseable_ReturnsOriginalText()
        {
            var result = ExcelCellCoercer.Coerce(new JValue("twelve"), ExcelColumnType.Number);

            Assert.Equal("twelve", result);
        }

        [Fact]
        public void Coerce_CurrencyDollarString_ReturnsDouble()
        {
            var result = ExcelCellCoercer.Coerce(new JValue("$12,500.00"), ExcelColumnType.Currency);

            Assert.Equal(12500.0, Assert.IsType<double>(result));
        }

        [Fact]
        public void Coerce_CurrencyRawNumber_ReturnsDouble()
        {
            var result = ExcelCellCoercer.Coerce(new JValue(12500), ExcelColumnType.Currency);

            Assert.Equal(12500.0, Assert.IsType<double>(result));
        }

        [Fact]
        public void Coerce_CurrencyExoticSymbol_ReturnsOriginalText()
        {
            var result = ExcelCellCoercer.Coerce(new JValue("\u20B91,200"), ExcelColumnType.Currency);

            Assert.Equal("\u20B91,200", result);
        }

        [Theory]
        [InlineData(true, true)]
        [InlineData(false, false)]
        [InlineData("true", true)]
        [InlineData("FALSE", false)]
        public void Coerce_BooleanValues_ReturnsBool(object input, bool expected)
        {
            var result = ExcelCellCoercer.Coerce(new JValue(input), ExcelColumnType.Boolean);

            Assert.Equal(expected, Assert.IsType<bool>(result));
        }

        [Fact]
        public void Coerce_BooleanUnparseable_ReturnsOriginalText()
        {
            var result = ExcelCellCoercer.Coerce(new JValue("maybe"), ExcelColumnType.Boolean);

            Assert.Equal("maybe", result);
        }

        [Fact]
        public void Coerce_NullReference_ReturnsNullForTextAndCurrency()
        {
            Assert.Null(ExcelCellCoercer.Coerce(null, ExcelColumnType.Text));
            Assert.Null(ExcelCellCoercer.Coerce(null, ExcelColumnType.Currency));
        }

        [Fact]
        public void Coerce_NullJsonToken_ReturnsNullForTextAndCurrency()
        {
            Assert.Null(ExcelCellCoercer.Coerce(JValue.CreateNull(), ExcelColumnType.Text));
            Assert.Null(ExcelCellCoercer.Coerce(JValue.CreateNull(), ExcelColumnType.Currency));
        }
    }
}
