using System;
using System.IO;
using System.Text;
using System.Net;
using System.Net.Sockets;
using System.Net.Security;
using System.Threading;
using System.Text.RegularExpressions;
using System.Security.Authentication;
using System.Security.Cryptography.X509Certificates;
using System.Collections.Generic;
namespace Panoburg {
    internal sealed class LocalHost : IDisposable {
        const int Port = 37423;
        readonly TcpListener listener = new TcpListener(IPAddress.Loopback,Port);
        readonly SemaphoreSlim slots = new SemaphoreSlim(16);
        X509Certificate2 cert;
        volatile bool stopped;
        internal static void Log(Exception e) {
            try {
                var path=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"Panoburg");
                Directory.CreateDirectory(path);
                File.AppendAllText(Path.Combine(path,"Panoburg.log"),DateTime.Now.ToString("s")+" "+e.Message+Environment.NewLine);
            } catch {}
        }
        internal void Start() {
            string id=File.ReadAllText(Path.Combine(Addin.Folder,"thumbprint.txt")).Trim();
            using(var store=new X509Store(StoreName.My,StoreLocation.CurrentUser)) {
                store.Open(OpenFlags.ReadOnly);
                var found=store.Certificates.Find(X509FindType.FindByThumbprint,id,false);
                if (found.Count!=1 || !found[0].HasPrivateKey || found[0].NotAfter<=DateTime.Now)
                    throw new InvalidOperationException("Yerel sertifika bulunamadı veya süresi doldu. Kurulumu yenileyin.");
                Start(found[0]);
            }
        }
        internal void Start(X509Certificate2 certificate) {
            cert=certificate;
            listener.ExclusiveAddressUse=true;
            listener.Start(32);
            new Thread(Accept){IsBackground=true,Name="Panoburg HTTPS"}.Start();
        }
        void Accept() {
            while(!stopped) {
                try {
                    var client=listener.AcceptTcpClient();
                    if (!slots.Wait(0)) {client.Close();continue;}
                    ThreadPool.QueueUserWorkItem(Serve, client);
                } catch(Exception e) {if (!stopped) Log(e); break;}
            }
        }
        public void Dispose() {stopped=true;listener.Stop();}
        static readonly Dictionary<string,string> files=new Dictionary<string,string> {
            {"index.html","text/html; charset=utf-8"},{"app.js","application/javascript; charset=utf-8"},
            {"styles.css","text/css; charset=utf-8"},{"assets/icon-32.png","image/png"},
            {"assets/icon-64.png","image/png"},{"assets/icon-80.png","image/png"},
            {"assets/heritage/map.html","text/html; charset=utf-8"},
            {"assets/heritage/map.css","text/css; charset=utf-8"},
            {"assets/heritage/map.js","application/javascript; charset=utf-8"},
            {"assets/heritage/data.json","application/json; charset=utf-8"},
            {"assets/pannellum/pannellum.js","application/javascript"},{"assets/pannellum/pannellum.css","text/css"}
        };
        static void Send(Stream stream,string status,string type,byte[] data) {
            byte[] head=Encoding.ASCII.GetBytes("HTTP/1.1 "+status+"\r\nContent-Type: "+type+
                "\r\nX-Content-Type-Options: nosniff\r\nCache-Control: no-store\r\nConnection: close\r\nContent-Length: "+data.Length+"\r\n\r\n");
            stream.Write(head,0,head.Length);stream.Write(data,0,data.Length);
        }
        static string Expand(string code) {
            var req=(HttpWebRequest)WebRequest.Create("https://maps.app.goo.gl/"+code);
            req.AllowAutoRedirect=false; req.Timeout=9000;
            using(var response=req.GetResponse()) {
                string address=response.Headers["Location"];
                if (address==null || !address.StartsWith("https://www.google.com/maps/",StringComparison.Ordinal))
                    throw new InvalidDataException("Harita bağlantısı geçerli değil.");
                return address;
            }
        }
        void Serve(object state) {
            try {
                using(var client=(TcpClient)state) {
                    client.ReceiveTimeout=10000;client.SendTimeout=10000;
                    using(var tls=new SslStream(client.GetStream(),false)) {
                        tls.AuthenticateAsServer(cert,false,SslProtocols.Tls12,false);
                        byte[] buf=new byte[16384]; int n=0;
                        string headers="";
                        while(n<buf.Length) {
                            int r=tls.Read(buf,n,buf.Length-n);if(r==0)return;n+=r;
                            headers=Encoding.ASCII.GetString(buf,0,n);
                            if(headers.Contains("\r\n\r\n"))break;
                        }
                        if(!headers.Contains("\r\n\r\n") || !Regex.IsMatch(headers,@"(?im)^Host: localhost:37423\r?$"))return;
                        var parts=headers.Split('\r')[0].Split(' ');
                        if(parts.Length!=3 || parts[0]!="GET" || !parts[1].StartsWith("/"))return;
                        string name=parts[1].Substring(1).Split('?')[0];
                        if(name=="")name="index.html";
                        string type;
                        if(files.TryGetValue(name,out type)) {
                            Send(tls,"200 OK",type,File.ReadAllBytes(Path.Combine(Addin.Folder,name)));return;
                        }
                        var match=Regex.Match(name,@"^maps-link/([A-Za-z0-9_-]{4,96})$");
                        if(match.Success) {
                            try {Send(tls,"200 OK","text/plain",Encoding.UTF8.GetBytes(Expand(match.Groups[1].Value)));}
                            catch(Exception e){Log(e);Send(tls,"502 Bad Gateway","text/plain",new byte[0]);}
                        } else Send(tls,"404 Not Found","text/plain",new byte[0]);
                    }
                }
            } catch(IOException) {} catch(AuthenticationException) {} catch(Exception e) {Log(e);}
            finally { slots.Release(); }
        }
    }
}
