using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeToPdf
{
    /// <summary>
    /// Sends the user's feedback straight to the author's Google Form (HTTP POST to formResponse),
    /// without opening a browser. The form's text field id is read from the form page at send time,
    /// so the form can be edited later without a new build.
    /// </summary>
    internal static class Feedback
    {
        internal const string FormUrl = "https://forms.gle/s9o4k8mr3eGEXiTY6";
        internal const string Mail = "kingdom2249@gmail.com";

        public static string Header() =>
            "[Office Pi " + Ui.Version + " | " + Environment.OSVersion.VersionString + (Environment.Is64BitOperatingSystem ? " x64" : " x86") +
            " | " + DateTime.Now.ToString("yyyy-MM-dd HH:mm") + "]";

        /// <summary>Throws with a readable message when the feedback could not be delivered.</summary>
        public static void Send(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) throw new ArgumentException("Anh chị chưa nhập nội dung góp ý.");
            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; } catch { }

            // 1) Open the form (follows the forms.gle redirect) and find its text fields.
            string page, viewUrl;
            var get = (HttpWebRequest)WebRequest.Create(FormUrl);
            get.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) OfficePi/" + Ui.Version;
            get.AllowAutoRedirect = true;
            get.Timeout = 20000;
            using (var resp = (HttpWebResponse)get.GetResponse())
            using (var rd = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
            {
                page = rd.ReadToEnd();
                viewUrl = resp.ResponseUri.GetLeftPart(UriPartial.Path);
            }
            var fields = TextFields(page);
            if (fields.Count == 0) throw new Exception("Không đọc được form góp ý (không thấy ô nhập chữ).");

            // Paragraph field gets the message; a second text field (if any) gets the app/Windows info.
            var main = fields.Find(f => f.Paragraph) ?? fields[0];
            var data = new StringBuilder();
            data.Append("entry.").Append(main.Entry).Append('=').Append(Uri.EscapeDataString(text.Trim() + "\n\n" + Header()));
            var extra = fields.Find(f => f != main);
            if (extra != null) data.Append("&entry.").Append(extra.Entry).Append('=').Append(Uri.EscapeDataString(Header()));
            var fbzx = Regex.Match(page, "name=\"fbzx\" value=\"([^\"]+)\"");
            if (fbzx.Success) data.Append("&fbzx=").Append(Uri.EscapeDataString(fbzx.Groups[1].Value));

            // 2) Submit.
            string postUrl = Regex.Replace(viewUrl, "/viewform$", "/formResponse");
            if (!postUrl.EndsWith("/formResponse")) postUrl = postUrl.TrimEnd('/') + "/formResponse";
            var post = (HttpWebRequest)WebRequest.Create(postUrl);
            post.Method = "POST";
            post.ContentType = "application/x-www-form-urlencoded";
            post.UserAgent = get.UserAgent;
            post.Timeout = 20000;
            byte[] body = Encoding.UTF8.GetBytes(data.ToString());
            using (var s = post.GetRequestStream()) s.Write(body, 0, body.Length);
            try
            {
                using (var resp = (HttpWebResponse)post.GetResponse())
                    if ((int)resp.StatusCode >= 300) throw new Exception("Máy chủ trả về mã " + (int)resp.StatusCode + ".");
            }
            catch (WebException ex) when (ex.Response is HttpWebResponse r)
            {
                throw new Exception("Form góp ý từ chối nội dung (mã " + (int)r.StatusCode + "). Có thể form có câu hỏi bắt buộc khác.", ex);
            }
        }

        private sealed class Field { public long Entry; public bool Paragraph; }

        /// <summary>Short-answer (type 0) and paragraph (type 1) questions in FB_PUBLIC_LOAD_DATA_.</summary>
        private static List<Field> TextFields(string page)
        {
            var list = new List<Field>();
            // [itemId,"Title",description|null,type,[[entryId,...
            var rx = new Regex("\\[\\d+,\"(?:[^\"\\\\]|\\\\.)*\",(?:null|\"(?:[^\"\\\\]|\\\\.)*\"),([01]),\\[\\[(\\d+),");
            foreach (Match m in rx.Matches(page))
                list.Add(new Field { Paragraph = m.Groups[1].Value == "1", Entry = long.Parse(m.Groups[2].Value) });
            if (list.Count == 0)
                foreach (Match m in Regex.Matches(page, "name=\"entry\\.(\\d+)\""))
                    list.Add(new Field { Entry = long.Parse(m.Groups[1].Value) });
            return list;
        }
    }
}
