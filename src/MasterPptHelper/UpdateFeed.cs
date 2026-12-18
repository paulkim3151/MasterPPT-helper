using System;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Threading;

namespace MasterPptHelper
{
    // The subset of SemVer emitted by Write-Version.ps1. Never compare versions as strings.
    internal sealed class AppVersion : IComparable<AppVersion>
    {
        static readonly Regex Pattern=new Regex(
            @"\A((?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*))(?:-(dev|beta|rc)\.(0|[1-9][0-9]*))?\z");
        readonly Version number;
        readonly int stage,sequence;
        public readonly string Channel;
        public AppVersion(string value)
        {
            var m=Pattern.Match(value??"");
            if(!m.Success || !Version.TryParse(m.Groups[1].Value,out number) ||
                number.Major>65534 || number.Minor>65534 || number.Build>65534)
                throw new InvalidDataException("Bad version");
            Channel=m.Groups[2].Success?m.Groups[2].Value:"stable";
            stage=Array.IndexOf(new[]{"dev","beta","rc","stable"},Channel);
            if(stage!=3 && !int.TryParse(m.Groups[3].Value,out sequence))throw new InvalidDataException("Bad sequence");
        }
        public int CompareTo(AppVersion other)
        {
            int result=number.CompareTo(other.number);
            if(result==0)result=stage.CompareTo(other.stage);
            return result!=0?result:sequence.CompareTo(other.sequence);
        }
        public static bool Accept(string current,string candidate,bool preview)
        {
            var next=new AppVersion(candidate);
            return next.Channel!="dev" && (preview || next.Channel=="stable") && next.CompareTo(new AppVersion(current))>0;
        }
    }

    [DataContract]
    internal sealed class ReleaseInfo
    {
        [DataMember(IsRequired=true)] public string version {get;set;}
        [DataMember(IsRequired=true)] public string channel {get;set;}
        [DataMember(IsRequired=true)] public string sha256 {get;set;}
        [DataMember(IsRequired=true)] public int size {get;set;}
        [DataMember] public string ko {get;set;}
        [DataMember] public string en {get;set;}
        [DataMember] public string publishedAt {get;set;}
    }

    internal sealed class UpdateFeed
    {
        public const string Repo="https://github.com/paulkim3151/MasterPPT-helper/releases/";
        public const string Asset="MasterPPT.Helper.exe";
        const int MaxExe=64*1024*1024;
        readonly Func<string,int,CancellationToken,byte[]> fetch;
        readonly string key;
        public UpdateFeed():this(ReadKey(),Get) {}
        internal UpdateFeed(string publicKey,Func<string,int,CancellationToken,byte[]> download)
        {
            key=publicKey;fetch=download;
        }
        static string ReadKey()
        {
            using(var reader=new StreamReader(Assembly.GetExecutingAssembly().GetManifestResourceStream("UpdatePublicKey.xml")))
                return reader.ReadToEnd();
        }
        internal static string Digest(byte[] data)
        {
            using(var sha=SHA256.Create())return BitConverter.ToString(sha.ComputeHash(data)).Replace("-","");
        }
        internal static bool Allowed(Uri uri)
        {
            return uri.Scheme=="https" && uri.IsDefaultPort && uri.UserInfo=="" &&
                (uri.Host=="github.com" || uri.Host=="api.github.com" || uri.Host=="release-assets.githubusercontent.com" ||
                 uri.Host=="objects.githubusercontent.com" || uri.Host=="github-releases.githubusercontent.com");
        }
        static byte[] Get(string url,int limit,CancellationToken token)
        {
            Uri uri=new Uri(url);
            for(int hop=0;hop<5;hop++) {
                token.ThrowIfCancellationRequested();
                if(!Allowed(uri))throw new InvalidDataException("Unsafe redirect");
                var request=(HttpWebRequest)WebRequest.Create(uri);
                request.UserAgent="MasterPPT-Helper/"+BuildInfo.Version;
                request.AllowAutoRedirect=false;
                request.Timeout=12000;request.ReadWriteTimeout=15000;
                using(token.Register(request.Abort))
                using(var response=(HttpWebResponse)request.GetResponse()) {
                    if((int)response.StatusCode>=300 && (int)response.StatusCode<400) {
                        uri=new Uri(uri,response.Headers["Location"]);continue;
                    }
                    if(response.StatusCode!=HttpStatusCode.OK || response.ContentLength>limit)
                        throw new InvalidDataException("Invalid response");
                    using(var stream=response.GetResponseStream())
                    using(var data=new MemoryStream()) {
                        byte[] buffer=new byte[65536];
                        int count;
                        while((count=stream.Read(buffer,0,buffer.Length))>0) {
                            token.ThrowIfCancellationRequested();
                            if(data.Length+count>limit)throw new InvalidDataException("Response too large");
                            data.Write(buffer,0,count);
                        }
                        return data.ToArray();
                    }
                }
            }
            throw new InvalidDataException("Too many redirects");
        }
        static T Parse<T>(byte[] bytes)
        {
            using(var stream=new MemoryStream(bytes))return (T)new DataContractJsonSerializer(typeof(T)).ReadObject(stream);
        }
        internal ReleaseInfo Verify(byte[] manifest,byte[] signature)
        {
            if(manifest.Length>65536 || signature.Length>1024)throw new InvalidDataException();
            using(var rsa=new RSACryptoServiceProvider()) {
                rsa.PersistKeyInCsp=false;
                rsa.FromXmlString(key);
                if(!rsa.VerifyData(manifest,"SHA256",signature))throw new CryptographicException("Invalid update signature");
            }
            var info=Parse<ReleaseInfo>(manifest);
            if(info==null || new AppVersion(info.version).Channel!=info.channel || info.channel=="dev" ||
                info.size<=0 || info.size>MaxExe || !Regex.IsMatch(info.sha256??"",@"\A[a-fA-F0-9]{64}\z"))
                throw new InvalidDataException("Invalid release");
            return info;
        }
        [DataContract]
        sealed class Tag
        {
            [DataMember] public string tag_name {get;set;}
            [DataMember] public bool draft {get;set;}
        }
        // The public latest redirect excludes prereleases. Only opt-in clients query the API.
        string Preview(CancellationToken token)
        {
            var tags=Parse<Tag[]>(fetch("https://api.github.com/repos/paulkim3151/MasterPPT-helper/releases?per_page=30",2097152,token));
            string best=null;
            foreach(var tag in tags) {
                if(tag.draft || tag.tag_name==null || !tag.tag_name.StartsWith("v"))continue;
                string value=tag.tag_name.Substring(1);
                try {if(AppVersion.Accept(best??BuildInfo.Version,value,true))best=value;}
                catch(InvalidDataException) {continue;}
            }
            return best;
        }
        internal ReleaseInfo Check(bool preview,string skip,string directory,CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            string tag=preview?Preview(token):null;
            if(preview && tag==null)return null;
            string prefix=Repo+(preview?"download/v"+tag+"/":"latest/download/");
            byte[] manifest;
            try {manifest=fetch(prefix+"latest.json",65536,token);}
            catch(WebException ex) {
                var response=ex.Response as HttpWebResponse;
                if(!preview && response!=null && response.StatusCode==HttpStatusCode.NotFound) {
                    response.Close();return null; // No stable update feed published yet.
                }
                throw;
            }
            byte[] signature=fetch(prefix+"latest.json.sig",1024,token);
            var info=Verify(manifest,signature);
            if((preview && info.version!=tag) || !AppVersion.Accept(BuildInfo.Version,info.version,preview) || info.version==skip)
                return null;
            token.ThrowIfCancellationRequested();
            Directory.CreateDirectory(directory);
            File.WriteAllBytes(Path.Combine(directory,"latest.json.sig"),signature);
            File.WriteAllBytes(Path.Combine(directory,"latest.json"),manifest);
            return info;
        }
        internal void Download(ReleaseInfo info,string directory,CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            byte[] exe=fetch(Repo+"download/v"+info.version+"/"+Asset,info.size,token);
            token.ThrowIfCancellationRequested();
            VerifyBytes(info,exe);
            token.ThrowIfCancellationRequested();
            File.WriteAllBytes(Path.Combine(directory,Asset),exe);
        }
        static void VerifyBytes(ReleaseInfo info,byte[] exe)
        {
            if(exe.Length!=info.size || !string.Equals(Digest(exe),info.sha256,StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Invalid update hash");
        }
        internal ReleaseInfo CachedInfo(string directory,string expected,bool preview)
        {
            string json=Path.Combine(directory,"latest.json"),sig=json+".sig";
            if(new FileInfo(json).Length>65536 || new FileInfo(sig).Length>1024)throw new InvalidDataException();
            var info=Verify(File.ReadAllBytes(json),File.ReadAllBytes(sig));
            if((expected!=null && info.version!=expected) || !AppVersion.Accept(BuildInfo.Version,info.version,preview))
                throw new InvalidDataException();
            return info;
        }
        internal byte[] Load(string directory,string expected,bool preview,out ReleaseInfo info)
        {
            info=CachedInfo(directory,expected,preview);
            string exe=Path.Combine(directory,Asset);
            if(new FileInfo(exe).Length!=info.size)throw new InvalidDataException();
            var bytes=File.ReadAllBytes(exe);
            VerifyBytes(info,bytes);
            return bytes;
        }
    }
}
