using System;
using System.IO;
using System.Threading.Tasks;

namespace Campus
{
    internal sealed partial class Client
    {
        internal void Preview(){
            Pool(null,EventArgs.Empty);
            ShowAccount(ReadSlot(0));
            if(password.Text!="Demo-pass-1" || password.UseSystemPasswordChar || password.PasswordChar!=0)
                throw new Exception("primary password");
            Tests.Log("PASS visible passwords: primary and second account");
            ShowAccount(null);
        }
        internal async Task Exercise(string folder)
        {
            // Never touch the user's startup key, real login or network during this test.
            directory = folder;
            Account stored = null;
            bool enabled = false;
            int calls = 0;
            loadAccount = () => stored;
            saveAccount = value => stored = value;
            setStartup = (value,path) => enabled = value;
            checkNetwork = async (form,dir,login,token) => {
                calls++;
                await Task.Delay(120,token);
                return Result.Away;
            };
            user.Text = "test-account";
            if (Save()) throw new Exception("missing password");
            password.Text = "mock-secret";
            interval.Text = "4";
            if (Save() || stored != null) throw new Exception("invalid interval");
            interval.Text = "5";
            startup.Checked = true;
            if (!Save() || !enabled || stored.Password != "mock-secret" || password.Text != "mock-secret" || password.UseSystemPasswordChar)
                throw new Exception("save");
            ShowAccount(null);
            ShowAccount(stored);
            if(password.Text!="mock-secret" || password.PasswordChar!=0 || password.UseSystemPasswordChar || dirty)
                throw new Exception("visible stored password");
            startup.Checked = false;
            if (!Save() || enabled || stored.Password != "mock-secret")
                throw new Exception("retain password");
            user.Text = "other-account";
            if (Save()) throw new Exception("must re-enter password");
            user.Text = "test-account";
            Toggle(null,null);
            Manual(null,null);
            if (!Settings.Read(folder).Monitoring || calls != 1) throw new Exception("overlap");
            await Task.Delay(5550);
            if (calls != 2 || Visible) throw new Exception("silent polling: " + calls);
            Toggle(null,null);
            await Task.Delay(250);
            if (Settings.Read(folder).Monitoring || pending != null) throw new Exception("pause");
            Manual(null,null);
            await Task.Delay(300);
            if (calls != 3 || settings.Monitoring || Visible) throw new Exception("manual");
            checkNetwork = (form,dir,account,token) => Task.FromResult(Result.Rejected);
            Toggle(null,null);
            if (settings.Monitoring || Settings.Read(folder).Monitoring) throw new Exception("rejection");
            string json = File.ReadAllText(Path.Combine(directory,"client.json"));
            if (json.Contains(stored.User) || json.Contains(stored.Password)) throw new Exception("configuration leak");
            Tests.Log("PASS panel: edit, autostart switch, two silent cycles, pause, manual, rejection, credentials isolated");
        }
    }
}
