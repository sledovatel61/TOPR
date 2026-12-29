using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace Topr.Core
{
    /// <summary>
    /// SHA-256 helpers. Used for hidden duplicates (same bytes under different names),
    /// for template identity and for the audit trail of every version.
    /// </summary>
    public static class Hashing
    {
        public static string Sha256File(string path)
        {
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (SHA256 sha = SHA256.Create())
                {
                    byte[] hash = sha.ComputeHash(fs);
                    return ToHex(hash);
                }
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }

        public static string Sha256Text(string text)
        {
            using (SHA256 sha = SHA256.Create())
            {
                return ToHex(sha.ComputeHash(Encoding.UTF8.GetBytes(text ?? string.Empty)));
            }
        }

        public static string Short(string hash, int length)
        {
            if (string.IsNullOrEmpty(hash)) return string.Empty;
            return hash.Length <= length ? hash : hash.Substring(0, length);
        }

        private static string ToHex(byte[] bytes)
        {
            StringBuilder sb = new StringBuilder(bytes.Length * 2);
            for (int i = 0; i < bytes.Length; i++) sb.Append(bytes[i].ToString("x2"));
            return sb.ToString();
        }
    }
}
