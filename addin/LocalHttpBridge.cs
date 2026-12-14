using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;

namespace PdmsMcpAddin
{
    public delegate Dictionary<string, object> HttpRequestHandler(string method, string path, Dictionary<string, object> body);

    /// <summary>
    /// 基于 TcpListener(127.0.0.1) 的轻量 HTTP/1.1 服务，无需管理员权限或 URL ACL。
    /// </summary>
    public sealed class LocalHttpBridge : IDisposable
    {
        private readonly int _port;
        private readonly HttpRequestHandler _handler;
        private readonly Action<string> _log;
        private TcpListener _listener;
        private Thread _acceptThread;
        private volatile bool _running;

        public LocalHttpBridge(int port, HttpRequestHandler handler, Action<string> log)
        {
            _port = port;
            _handler = handler;
            _log = log;
        }

        public void Start()
        {
            if (_running) return;
            _listener = new TcpListener(IPAddress.Loopback, _port);
            _listener.Start();
            _running = true;
            _acceptThread = new Thread(AcceptLoop);
            _acceptThread.IsBackground = true;
            _acceptThread.Name = "PdmsMcpHttpAccept";
            _acceptThread.Start();
            Log("LocalHttpBridge listening on http://127.0.0.1:" + _port + "/");
        }

        public void Stop()
        {
            _running = false;
            try
            {
                if (_listener != null) _listener.Stop();
            }
            catch { }
        }

        public void Dispose()
        {
            Stop();
        }

        private void Log(string msg)
        {
            if (_log != null) _log(msg);
        }

        private void AcceptLoop()
        {
            while (_running)
            {
                try
                {
                    TcpClient client = _listener.AcceptTcpClient();
                    ThreadPool.QueueUserWorkItem(HandleClient, client);
                }
                catch (SocketException)
                {
                    if (!_running) break;
                }
                catch (Exception ex)
                {
                    if (_running) Log("AcceptLoop error: " + ex.Message);
                }
            }
        }

        private void HandleClient(object state)
        {
            using (TcpClient client = (TcpClient)state)
            {
                client.ReceiveTimeout = 30000;
                client.SendTimeout = 30000;
                try
                {
                    using (NetworkStream stream = client.GetStream())
                    {
                        string method, path, bodyText;
                        if (!ReadHttpRequest(stream, out method, out path, out bodyText))
                            return;

                        int statusCode = 200;
                        Dictionary<string, object> responseObj;
                        try
                        {
                            Dictionary<string, object> reqBody = string.IsNullOrEmpty(bodyText)
                                ? new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase)
                                : SimpleJson.DeserializeObject(bodyText);
                            responseObj = _handler(method, path, reqBody);
                        }
                        catch (TimeoutException tex)
                        {
                            statusCode = 504;
                            responseObj = MakeError("TIMEOUT", tex.Message);
                        }
                        catch (ArgumentException aex)
                        {
                            statusCode = 400;
                            responseObj = MakeError("BAD_REQUEST", aex.Message);
                        }
                        catch (Exception ex)
                        {
                            statusCode = 500;
                            responseObj = MakeError("INTERNAL_ERROR", ex.Message);
                            Log("Request error [" + method + " " + path + "]: " + ex);
                        }

                        WriteHttpResponse(stream, statusCode, SimpleJson.Serialize(responseObj));
                    }
                }
                catch (Exception ex)
                {
                    Log("Client error: " + ex.Message);
                }
            }
        }

        private static Dictionary<string, object> MakeError(string code, string message)
        {
            Dictionary<string, object> d = new Dictionary<string, object>();
            d["ok"] = false;
            d["error_code"] = code;
            d["error"] = message;
            return d;
        }

        private static bool ReadHttpRequest(NetworkStream stream, out string method, out string path, out string body)
        {
            method = null;
            path = null;
            body = "";

            MemoryStream headerBuf = new MemoryStream();
            byte[] one = new byte[1];
            int matchState = 0;
            while (headerBuf.Length < 65536)
            {
                int n = stream.Read(one, 0, 1);
                if (n <= 0) return false;
                byte b = one[0];
                headerBuf.WriteByte(b);
                if ((matchState == 0 && b == '\r') ||
                    (matchState == 1 && b == '\n') ||
                    (matchState == 2 && b == '\r') ||
                    (matchState == 3 && b == '\n'))
                {
                    matchState++;
                    if (matchState == 4) break;
                }
                else
                {
                    matchState = (b == '\r') ? 1 : 0;
                }
            }

            string headerText = Encoding.ASCII.GetString(headerBuf.ToArray());
            string[] lines = headerText.Split(new string[] { "\r\n" }, StringSplitOptions.None);
            if (lines.Length == 0) return false;

            string[] reqLine = lines[0].Split(' ');
            if (reqLine.Length < 2) return false;
            method = reqLine[0].ToUpperInvariant();
            path = reqLine[1];
            int qIdx = path.IndexOf('?');
            if (qIdx >= 0) path = path.Substring(0, qIdx);

            int contentLength = 0;
            for (int i = 1; i < lines.Length; i++)
            {
                string line = lines[i];
                if (string.IsNullOrEmpty(line)) break;
                int colon = line.IndexOf(':');
                if (colon > 0)
                {
                    string k = line.Substring(0, colon).Trim();
                    string v = line.Substring(colon + 1).Trim();
                    if (string.Equals(k, "Content-Length", StringComparison.OrdinalIgnoreCase))
                    {
                        int.TryParse(v, out contentLength);
                    }
                }
            }

            if (contentLength > 0)
            {
                if (contentLength > 10 * 1024 * 1024)
                    throw new ArgumentException("Request body too large.");
                byte[] bodyBytes = new byte[contentLength];
                int readTotal = 0;
                while (readTotal < contentLength)
                {
                    int n = stream.Read(bodyBytes, readTotal, contentLength - readTotal);
                    if (n <= 0) break;
                    readTotal += n;
                }
                body = Encoding.UTF8.GetString(bodyBytes, 0, readTotal);
            }
            return true;
        }

        private static void WriteHttpResponse(NetworkStream stream, int statusCode, string jsonBody)
        {
            string statusText = statusCode == 200 ? "OK" :
                                statusCode == 400 ? "Bad Request" :
                                statusCode == 404 ? "Not Found" :
                                statusCode == 504 ? "Gateway Timeout" : "Internal Server Error";
            byte[] bodyBytes = Encoding.UTF8.GetBytes(jsonBody);
            string header =
                "HTTP/1.1 " + statusCode + " " + statusText + "\r\n" +
                "Content-Type: application/json; charset=utf-8\r\n" +
                "Content-Length: " + bodyBytes.Length + "\r\n" +
                "Connection: close\r\n\r\n";
            byte[] headerBytes = Encoding.ASCII.GetBytes(header);
            stream.Write(headerBytes, 0, headerBytes.Length);
            stream.Write(bodyBytes, 0, bodyBytes.Length);
            stream.Flush();
        }
    }
}
