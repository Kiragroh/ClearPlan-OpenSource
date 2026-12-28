using System;
using System.Collections.Generic;

namespace ClearPlan.Core.Review
{
    /// <summary>"1AA2" before "1AA10": digits are compared as numbers.</summary>
    public sealed class NaturalOrder : IComparer<string>
    {
        public static readonly NaturalOrder Instance = new NaturalOrder();

        public int Compare(string a, string b)
        {
            a = a ?? string.Empty; b = b ?? string.Empty; int i = 0, k = 0;
            while (i < a.Length && k < b.Length)
            {
                if (IsDigit(a[i]) && IsDigit(b[k]))
                {
                    string left = Digits(a, ref i), right = Digits(b, ref k);
                    int order = left.Length != right.Length ? left.Length.CompareTo(right.Length) : string.CompareOrdinal(left, right);
                    if (order != 0) return order;
                }
                else
                {
                    int order = char.ToUpperInvariant(a[i++]).CompareTo(char.ToUpperInvariant(b[k++])); if (order != 0) return order;
                }
            }
            int rest = (a.Length - i).CompareTo(b.Length - k); return rest != 0 ? rest : string.CompareOrdinal(a, b);
        }

        private static bool IsDigit(char value) { return value >= '0' && value <= '9'; }
        private static string Digits(string text, ref int index) { int start = index; while (index < text.Length && IsDigit(text[index])) index++; return text.Substring(start, index - start).TrimStart('0'); }
    }
}
