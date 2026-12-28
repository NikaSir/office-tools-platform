using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Pipes;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeTools {
    // Add-in -> Launcher only. No path, executable, shell code or arbitrary arguments
    // are accepted. Per-user, per-session, bounded local IPC; no MAPI IDs are logged.
    internal sealed class ManagedCommands : IDisposable {
        internal const int MaximumPayload = 8200;
        const int DeadlineMilliseconds=2500;
        readonly object gate=new object();
        readonly string name;
        readonly PipeSecurity security;
        readonly Func<string[],bool> receive;
        NamedPipeServerStream active;
        bool disposed;
        internal ManagedCommands(Func<string[],bool> receive) {
            this.receive=receive;
            using(var user=WindowsIdentity.GetCurrent())
            using(var current=Process.GetCurrentProcess()) {
                name="OfficeTools.Launcher.Commands.v1."+user.User.Value+"."+current.SessionId.ToString(CultureInfo.InvariantCulture);
                security=new PipeSecurity();
                security.SetAccessRuleProtection(true,false);
                security.AddAccessRule(new PipeAccessRule(user.User,PipeAccessRights.FullControl,AccessControlType.Allow));
            }
            var thread=new Thread(Listen){IsBackground=true,Name="Office Tools managed commands"};
            thread.Start();
        }
        internal static bool IsMapiId(string value) {
            if(String.IsNullOrEmpty(value)||value.Length>4096||value.Length%2!=0)return false;
            foreach(char c in value)if(!Uri.IsHexDigit(c))return false;
            return true;
        }
        internal static string[] Parse(byte[] data) {
            if(data==null||data.Length==0||data.Length>MaximumPayload)return null;
            foreach(byte c in data)if(c>127||c==0||c==13)return null;
            string[] fields=Encoding.ASCII.GetString(data).Split('\n');
            if(fields.Length==1&&(fields[0]=="agenda"||fields[0]=="ticker"))return fields;
            if(fields.Length==3&&fields[0]=="tree"&&IsMapiId(fields[1])&&IsMapiId(fields[2]))return fields;
            return null;
        }
        private void Listen(){
            while(true){
                try{
                    NamedPipeServerStream pipe;
                    lock(gate){
                        if(disposed)return;
                        pipe=new NamedPipeServerStream(name,PipeDirection.InOut,1,PipeTransmissionMode.Byte,PipeOptions.Asynchronous,MaximumPayload+4,16,security);
                        active=pipe;
                    }
                    using(pipe){
                        pipe.WaitForConnection();
                        var deadline=Stopwatch.StartNew();
                        var length=new byte[4];
                        byte[] payload=null;
                        if(ReadExact(pipe,length,deadline)){
                            int count=BitConverter.ToInt32(length,0);
                            if(count>0&&count<=MaximumPayload){
                                var data=new byte[count];
                                if(ReadExact(pipe,data,deadline))payload=data;
                            }
                        }
                        var fields=Parse(payload);
                        bool accepted=fields!=null&&receive(fields);
                        var write=pipe.WriteAsync(new[]{(byte)(accepted?1:0)},0,1);
                        write.Wait(Math.Max(1,DeadlineMilliseconds-(int)deadline.ElapsedMilliseconds));
                    }
                }catch(ObjectDisposedException){return;}
                catch(UnauthorizedAccessException){return;}
                catch(IOException){Thread.Sleep(100);}
                catch(AggregateException){Thread.Sleep(100);}
                finally{lock(gate)active=null;}
            }
        }
        static bool ReadExact(Stream stream,byte[] buffer,Stopwatch deadline){
            int offset=0;
            while(offset<buffer.Length){
                int left=DeadlineMilliseconds-(int)deadline.ElapsedMilliseconds;
                if(left<=0)return false;
                Task<int> read=stream.ReadAsync(buffer,offset,buffer.Length-offset);
                if(!read.Wait(left)||read.Result==0)return false;
                offset+=read.Result;
            }
            return true;
        }
        public void Dispose(){lock(gate){disposed=true;active?.Dispose();}}
    }
}
