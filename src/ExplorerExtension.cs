using System;
using System.IO;
using System.IO.Compression;
using System.Diagnostics;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;

namespace OfficeTools {
    internal sealed class ExplorerInfo {
        internal bool Known, Supported, SignedCandidate, Installed, CanRemove;
        internal Version InstalledVersion;
        internal string FullName, Detail, Status;
        internal bool Can(ExtensionAction action){
            if(!Known||!Supported)return false;
            if(action==ExtensionAction.Remove)return Installed&&CanRemove;
            if(!SignedCandidate)return false;
            if(action==ExtensionAction.Install)return !Installed;
            return Installed&&CanRemove&&InstalledVersion<ExplorerExtension.PackageVersion;
        }
    }
    internal static class ExplorerExtension {
        internal const string Name="OfficeTools.SendToOutlook", Publisher="CN=Office Tools Test", DisplayVersion="0.1.0-beta001";
        internal static readonly Version PackageVersion=new Version(0,1,0,0);
        internal const string FileName="OfficeSendToOutlook.msix";
        static readonly string[] PayloadNames={"OfficeSendToOutlook.exe","OfficeExplorerOutlook.dll","LICENSE"};
        static readonly string[] PayloadHashes={"d196919a1a7ea6ca00f88cc09a1a971f9992c845decf5b2a4b0b0fcda5a6dfb7","c6a0f5d75802e6e6b7b0f1e08537aa900cfc5d64024ec6be47d9abe7de7e0638","0a4f8c2800e6daaeadf73851aa5b13af1d7b8611c158be277e4a357a1ff6f7bd"};
        static readonly string[] Required=PayloadNames.Concat(new[]{"AppxManifest.xml","AppxBlockMap.xml","[Content_Types].xml","AppxSignature.p7x","Assets/StoreLogo.png","Assets/Square150x150Logo.png","Assets/Square44x44Logo.png"}).ToArray();
        const string ExpectedManifest=@"<?xml version=""1.0"" encoding=""utf-8""?>
<Package xmlns=""http://schemas.microsoft.com/appx/manifest/foundation/windows10"" xmlns:uap=""http://schemas.microsoft.com/appx/manifest/uap/windows10"" xmlns:com=""http://schemas.microsoft.com/appx/manifest/com/windows10"" xmlns:desktop4=""http://schemas.microsoft.com/appx/manifest/desktop/windows10/4"" xmlns:desktop5=""http://schemas.microsoft.com/appx/manifest/desktop/windows10/5"" xmlns:rescap=""http://schemas.microsoft.com/appx/manifest/foundation/windows10/restrictedcapabilities"" IgnorableNamespaces=""uap com desktop4 desktop5 rescap"">
  <!-- Publisher is a template parameter; replace only with the approved signing identity. -->
  <Identity Name=""OfficeTools.SendToOutlook"" Publisher=""CN=Office Tools Test"" Version=""0.1.0.0"" ProcessorArchitecture=""x64"" />
  <Properties>
    <DisplayName>Office Tools Send to Outlook</DisplayName>
    <PublisherDisplayName>Office Tools</PublisherDisplayName>
    <Logo>Assets\StoreLogo.png</Logo>
  </Properties>
  <Dependencies>
    <TargetDeviceFamily Name=""Windows.Desktop"" MinVersion=""10.0.22000.0"" MaxVersionTested=""10.0.26100.0"" />
  </Dependencies>
  <Resources>
    <Resource Language=""ru-RU"" />
  </Resources>
  <Applications>
    <Application Id=""SendToOutlook"" Executable=""OfficeSendToOutlook.exe"" EntryPoint=""Windows.FullTrustApplication"">
      <uap:VisualElements DisplayName=""Office Tools Send to Outlook"" Description=""Compose an Outlook message from selected files"" BackgroundColor=""transparent"" Square150x150Logo=""Assets\Square150x150Logo.png"" Square44x44Logo=""Assets\Square44x44Logo.png"" />
      <Extensions>
        <com:Extension Category=""windows.comServer"">
          <com:ComServer>
            <com:SurrogateServer DisplayName=""Office Tools Outlook command"">
              <com:Class Id=""3f79c866-b17f-4af5-9dc0-377d124872d1"" Path=""OfficeExplorerOutlook.dll"" ThreadingModel=""STA"" />
            </com:SurrogateServer>
          </com:ComServer>
        </com:Extension>
        <desktop4:Extension Category=""windows.fileExplorerContextMenus"">
          <desktop4:FileExplorerContextMenus>
            <desktop5:ItemType Type=""*"">
              <desktop5:Verb Id=""SendThroughOutlook"" Clsid=""3f79c866-b17f-4af5-9dc0-377d124872d1"" />
            </desktop5:ItemType>
          </desktop4:FileExplorerContextMenus>
        </desktop4:Extension>
      </Extensions>
    </Application>
  </Applications>
  <Capabilities>
    <rescap:Capability Name=""runFullTrust"" />
  </Capabilities>
</Package>";
        internal static string PackagePath(string root)=>Path.Combine(root,"Extensions","Explorer",FileName);
        static XmlDocument ReadXml(Stream stream){
            var settings=new XmlReaderSettings{DtdProcessing=DtdProcessing.Prohibit,XmlResolver=null,IgnoreComments=true,IgnoreWhitespace=true,MaxCharactersInDocument=65536};
            var doc=new XmlDocument{XmlResolver=null};
            using(var reader=XmlReader.Create(stream,settings))doc.Load(reader);
            return doc;
        }
        static bool Equivalent(XmlElement a,XmlElement b){
            if(a.LocalName!=b.LocalName||a.NamespaceURI!=b.NamespaceURI||a.Attributes.Count!=b.Attributes.Count)return false;
            foreach(XmlAttribute attr in a.Attributes){
                var other=b.GetAttributeNode(attr.LocalName,attr.NamespaceURI);
                if(other==null||other.Value!=attr.Value)return false;
            }
            var x=a.ChildNodes.Cast<XmlNode>().ToArray();var y=b.ChildNodes.Cast<XmlNode>().ToArray();
            if(x.Length!=y.Length)return false;
            for(int i=0;i<x.Length;i++){
                if(x[i] is XmlElement xe&&y[i] is XmlElement ye){if(!Equivalent(xe,ye))return false;}
                else if(x[i].NodeType!=y[i].NodeType||x[i].Value!=y[i].Value)return false;
            }
            return true;
        }
        internal static bool ManifestMatches(Stream stream){
            using(var expected=new MemoryStream(Encoding.UTF8.GetBytes(ExpectedManifest)))
                return Equivalent(ReadXml(expected).DocumentElement,ReadXml(stream).DocumentElement);
        }
        internal static void VerifyCandidate(Stream stream){
            using(var zip=new ZipArchive(stream,ZipArchiveMode.Read,true)){
                var names=zip.Entries.Select(e=>e.FullName).ToArray();
                var allowed=new HashSet<string>(Required,StringComparer.Ordinal);
                allowed.Add("AppxMetadata/CodeIntegrity.cat");
                if(names.Length!=names.Distinct(StringComparer.OrdinalIgnoreCase).Count()||names.Any(n=>!allowed.Contains(n))||Required.Any(n=>!names.Contains(n)))
                    throw new InvalidDataException("Состав MSIX не соответствует проверенному комплекту или отсутствует подпись.");
                if(zip.Entries.Any(e=>e.Length>5*1024*1024)||zip.GetEntry("AppxSignature.p7x").Length==0)
                    throw new InvalidDataException("Некорректный размер MSIX/подписи.");
                for(int i=0;i<PayloadNames.Length;i++)using(var s=zip.GetEntry(PayloadNames[i]).Open())
                    if(!OfficeExtensions.MatchesHash(s,PayloadHashes[i]))throw new InvalidDataException("Контрольная сумма компонента MSIX не совпадает.");
                using(var manifest=zip.GetEntry("AppxManifest.xml").Open())
                    if(!ManifestMatches(manifest))throw new InvalidDataException("Манифест или издатель MSIX не соответствует проверенной конфигурации.");
            }
        }
        static FileStream OpenCandidate(string root){
            string path=PackagePath(root);
            if(!OfficeExtensions.Ordinary(path))throw new FileNotFoundException("Поместите подписанный OfficeSendToOutlook.msix в Extensions/Explorer.");
            var f=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read);
            try{if(f.Length>10*1024*1024)throw new IOException("MSIX слишком велик.");VerifyCandidate(f);return f;}
            catch{f.Dispose();throw;}
        }
        // Values are data, not PowerShell code. Only fixed Appx cmdlets are used.
        static string Literal(string value)=>"'"+value.Replace("'","''")+"'";
        const string Query="$p=@(Get-AppxPackage -Name 'OfficeTools.SendToOutlook' -PackageTypeFilter Main -ErrorAction Stop | Where-Object {$_.Name -eq 'OfficeTools.SendToOutlook'});";
        static string PowerShell(string command,bool readOnly=false){
            string script="$ErrorActionPreference='Stop';[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false);try{"+command+";exit 0}catch{[Console]::Error.WriteLine($_.Exception.Message);exit 1}";
            var start=new ProcessStartInfo(Path.Combine(Environment.SystemDirectory,"WindowsPowerShell","v1.0","powershell.exe"),"-NoLogo -NoProfile -NonInteractive -EncodedCommand "+Convert.ToBase64String(Encoding.Unicode.GetBytes(script))){
                UseShellExecute=false,CreateNoWindow=true,RedirectStandardOutput=true,RedirectStandardError=true,StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
            using(var process=Process.Start(start)){
                var stdout=process.StandardOutput.ReadToEndAsync();var stderr=process.StandardError.ReadToEndAsync();
                if(readOnly){
                    if(!process.WaitForExit(8000)){
                        try{if(!process.HasExited)process.Kill();}catch(InvalidOperationException){}
                        throw new TimeoutException("Проверка регистрации Appx заняла более 8 секунд.");
                    }
                    if(!Task.WaitAll(new Task[]{stdout,stderr},2000))throw new TimeoutException("Ответ Appx не получен.");
                }else{process.WaitForExit();Task.WaitAll(stdout,stderr);}
                if(process.ExitCode!=0)throw new IOException("Windows Appx: "+stderr.Result.Trim());
                return stdout.Result.Trim();
            }
        }
        internal static ExplorerInfo ReadState(string root){
            var info=new ExplorerInfo{Supported=Environment.Is64BitOperatingSystem&&Environment.OSVersion.Version.Build>=22000,Status="Требуется проверка"};
            if(!info.Supported){info.Detail="Нужна Windows 11 x64.";return info;}
            try{
                var result=PowerShell(Query+"if($p.Count -gt 1){throw 'Multiple matching packages'};if($p.Count -eq 1){[Console]::WriteLine([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes([string]$p[0].Publisher)));[Console]::WriteLine([string]$p[0].Version);[Console]::WriteLine([string]$p[0].PackageFullName)}",true);
                info.Known=true;info.Status="Не зарегистрирован";
                if(result.Length!=0){
                    string[] lines=result.Split(new[]{'\r','\n'},StringSplitOptions.RemoveEmptyEntries);
                    if(lines.Length!=3)throw new IOException("Неполный ответ Appx.");
                    var publisher=Encoding.UTF8.GetString(Convert.FromBase64String(lines[0]));
                    info.Installed=true;info.InstalledVersion=Version.Parse(lines[1]);info.FullName=lines[2];
                    info.CanRemove=String.Equals(publisher,Publisher,StringComparison.Ordinal)&&info.FullName.StartsWith(Name+"_",StringComparison.Ordinal);
                    info.Status=info.CanRemove?"Зарегистрирован · "+info.InstalledVersion:"Другой издатель";
                    if(!info.CanRemove)info.Detail="Найден пакет другого издателя. Команды заблокированы.";
                }
            }catch(Exception){info.Known=false;info.Status="Требуется проверка";info.Detail="Не удалось проверить регистрацию Appx.";}
            try{using(OpenCandidate(root))info.SignedCandidate=true;}
            catch(Exception){info.Detail=(info.Detail+" Нужен подписанный MSIX издателя "+Publisher+" в Extensions/Explorer.").Trim();}
            if(info.SignedCandidate)info.Detail=(info.Detail+" Состав проверен; доверие к подписи проверит Windows при установке.").Trim();
            return info;
        }
        internal static string Run(string root,ExtensionAction action){
            var info=ReadState(root);
            if(!info.Can(action))throw new InvalidOperationException("Команда недоступна. Проверьте состояние и подписанный пакет.");
            if(action==ExtensionAction.Remove){
                PowerShell(Query+"if($p.Count -ne 1 -or $p[0].Publisher -cne "+Literal(Publisher)+" -or $p[0].PackageFullName -cne "+Literal(info.FullName)+"){throw 'Package identity changed'};Remove-AppxPackage -Package $p[0].PackageFullName -ErrorAction Stop");
            }else using(OpenCandidate(root)){
                string guard=action==ExtensionAction.Install?"if($p.Count -ne 0){throw 'Package state changed'};":"if($p.Count -ne 1 -or $p[0].Publisher -cne "+Literal(Publisher)+" -or $p[0].PackageFullName -cne "+Literal(info.FullName)+"){throw 'Package identity changed'};";
                PowerShell(Query+guard+"Add-AppxPackage -Path "+Literal(PackagePath(root))+" -ErrorAction Stop");
            }
            var after=ReadState(root);
            if(!after.Known||(action==ExtensionAction.Remove?after.Installed:!after.Installed||!after.CanRemove||after.InstalledVersion!=PackageVersion))
                return "Windows завершила команду; итог регистрации не подтверждён. Проверьте состояние.";
            return action==ExtensionAction.Remove?"Пакет удалён для текущего пользователя.":"MSIX зарегистрирован для текущего пользователя. Проверьте команду Проводника (может потребоваться выход и повторный вход в Windows).";
        }
    }
}
