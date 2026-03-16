using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;  
using System.Threading;
using NUnit.Framework;
using Microsoft.Office.Interop.Outlook;

namespace OutlookAutomation.Tests
{
    // ── Edit these values before running ──────────────────────────────
    public static class TestConfig
    {
        public const string DisplayName  = "Test User";
        public const string EmailAddress = "testuser@example.com"; // ← your email
        public const string Password     = "YourPasswordHere";     // ← your password
        public const string ImapServer   = "imap.example.com";     // ← IMAP server
        public const int    ImapPort     = 993;
        public const bool   ImapUseSsl   = true;
        public const string SmtpServer   = "smtp.example.com";     // ← SMTP server
        public const int    SmtpPort     = 587;
        public const bool   SmtpUseSsl   = true;
        public const int    WaitMs       = 2000;
    }

    [TestFixture]
    public class OutlookAccountConfigTests
    {
        // nullable (?) tells C# these start as null — fixes the CS8618 warnings
        private Application? _outlookApp;
        private dynamic?     _rdoSession;
        private dynamic?     _newAccount;

        // ── This is the fix for GetActiveObject on .NET 8 ─────────────
        // We use a COM import to call the Windows ROT (Running Object Table)
        // directly — this is how you grab a running COM app on modern .NET
        [DllImport("ole32.dll")]
        private static extern int GetRunningObjectTable(
            uint reserved, out IRunningObjectTable pprot);

        [DllImport("ole32.dll")]
        private static extern int CreateBindCtx(
            uint reserved, out IBindCtx ppbc);

        private static object? GetActiveComObject(string progId)
        {
            // Walk the Windows Running Object Table to find a running
            // instance of the COM application we want (e.g. Outlook)
            GetRunningObjectTable(0, out IRunningObjectTable rot);
            rot.EnumRunning(out IEnumMoniker enumMoniker);
            IMoniker[] monikers = new IMoniker[1];

            while (enumMoniker.Next(1, monikers, IntPtr.Zero) == 0)
            {
                CreateBindCtx(0, out IBindCtx ctx);
                monikers[0].GetDisplayName(ctx, null, out string displayName);

                if (displayName.Contains(progId, StringComparison.OrdinalIgnoreCase))
                {
                    rot.GetObject(monikers[0], out object obj);
                    return obj;
                }
            }
            return null;
        }

        [SetUp]
        public void SetUp()
        {
            Console.WriteLine("--- SetUp: connecting to Outlook ---");

            // Try to grab already-running Outlook first
            var existingOutlook = GetActiveComObject("Outlook.Application");

            if (existingOutlook != null)
            {
                _outlookApp = (Application)existingOutlook;
                Console.WriteLine("  Attached to existing Outlook instance.");
            }
            else
            {
                // Outlook not running — launch it fresh
                Console.WriteLine("  Outlook not running — launching...");
                _outlookApp = new Application();
                _outlookApp.GetNamespace("MAPI").Logon("", "", false, false);
                Thread.Sleep(3000);
                Console.WriteLine("  Outlook launched.");
            }

            // Create Redemption session via COM ProgID —
            // no interop DLL needed, C# resolves calls at runtime via 'dynamic'
            Type? rdoType = Type.GetTypeFromProgID("Redemption.RDOSession");

            if (rdoType == null)
                throw new System.Exception(
                    "Redemption.RDOSession not found. " +
                    "Make sure you ran: regsvr32 C:\\libs\\Redemption\\Redemption.dll");

            _rdoSession = Activator.CreateInstance(rdoType);
            _rdoSession!.Logon("", "", false, false, 0, false);

            Console.WriteLine("  SetUp complete — Redemption session ready.");
        }

        [TearDown]
        public void TearDown()
        {
            Console.WriteLine("--- TearDown: releasing COM objects ---");
            _newAccount = null;
            try { _rdoSession?.Logoff(); }          catch { }
            try
            {
                if (_rdoSession != null)
                    Marshal.ReleaseComObject(_rdoSession);
            }
            catch { }
            try
            {
                if (_outlookApp != null)
                    Marshal.ReleaseComObject(_outlookApp);
            }
            catch { }
            Console.WriteLine("  TearDown complete.");
        }

        // ── Test 1: Add IMAP account ───────────────────────────────────
        [Test]
        [Order(1)]
        public void Test_AddImapAccount()
        {
            Console.WriteLine("\n>> Test 1: Adding IMAP account...");

            dynamic accounts = _rdoSession!.Accounts;

            // Check if account already exists to avoid duplicates on re-run
            bool alreadyExists = false;
            for (int i = 1; i <= (int)accounts.Count; i++)
            {
                dynamic a = accounts[i];
                if (((string)a.EmailAddress).Equals(
                    TestConfig.EmailAddress, StringComparison.OrdinalIgnoreCase))
                {
                    alreadyExists = true;
                    break;
                }
            }

            if (alreadyExists)
            {
                Assert.Ignore("Account already exists — skipping add.");
                return;
            }

            // Add the new mail account
            _newAccount = accounts.Add(TestConfig.EmailAddress, 0);

            _newAccount!.AccountName     = TestConfig.DisplayName;
            _newAccount.UserDisplayName  = TestConfig.DisplayName;
            _newAccount.EmailAddress     = TestConfig.EmailAddress;

            // IMAP incoming server
            _newAccount.IMAPServer   = TestConfig.ImapServer;
            _newAccount.IMAPPort     = TestConfig.ImapPort;
            _newAccount.IMAPUseSSL   = TestConfig.ImapUseSsl;
            _newAccount.IMAPUserName = TestConfig.EmailAddress;
            _newAccount.IMAPPassword = TestConfig.Password;

            // SMTP outgoing server
            _newAccount.SMTPServer   = TestConfig.SmtpServer;
            _newAccount.SMTPPort     = TestConfig.SmtpPort;
            _newAccount.SMTPUseSSL   = TestConfig.SmtpUseSsl;
            _newAccount.SMTPUserName = TestConfig.EmailAddress;
            _newAccount.SMTPPassword = TestConfig.Password;

            // Write settings to Outlook profile
            _newAccount.Save();
            Thread.Sleep(TestConfig.WaitMs);

            // Verify account now appears in Outlook
            bool found = false;
            for (int i = 1; i <= (int)accounts.Count; i++)
            {
                dynamic a = accounts[i];
                if (((string)a.EmailAddress).Equals(
                    TestConfig.EmailAddress, StringComparison.OrdinalIgnoreCase))
                {
                    found = true;
                    break;
                }
            }

            Assert.That(found, Is.True,
                "Account was not found after adding it. Check IMAP server settings.");

            Console.WriteLine("  IMAP account added successfully.");
        }

        // ── Test 2: Trigger login ──────────────────────────────────────
        [Test]
        [Order(2)]
        public void Test_LoginWithTestUser()
        {
            Console.WriteLine("\n>> Test 2: Triggering login via Send/Receive...");

            // SyncObjects = Outlook's Send/Receive groups
            // Calling Start() forces Outlook to connect and authenticate
            var ns = _outlookApp!.GetNamespace("MAPI");
            foreach (SyncObject syncGroup in ns.SyncObjects)
            {
                syncGroup.Start();
            }

            // Wait for the connection attempt to finish
            Thread.Sleep(TestConfig.WaitMs * 3);

            // 18 = rdoFolderSyncIssues — Outlook writes login errors here
            dynamic syncIssues = _rdoSession!.GetDefaultFolder(18);
            int errorCount = 0;
            try { errorCount = (int)syncIssues.Items.Count; } catch { }

            Console.WriteLine($"  Sync Issues folder has {errorCount} item(s).");

            Assert.That(errorCount, Is.EqualTo(0),
                $"Login produced {errorCount} error(s). " +
                "Check your email, password and server settings in TestConfig.");

            Console.WriteLine("  Login verified successfully.");
        }

        // ── Test 3: Check Inbox ────────────────────────────────────────
        [Test]
        [Order(3)]
        public void Test_CheckInboxIsAccessible()
        {
            Console.WriteLine("\n>> Test 3: Checking Inbox is accessible...");

            dynamic stores = _rdoSession!.Stores;
            dynamic? targetStore = null;

            // Loop through all mailbox stores to find ours
            for (int i = 1; i <= (int)stores.Count; i++)
            {
                dynamic s = stores[i];
                if (((string)s.OwnerEmailAddress).Equals(
                    TestConfig.EmailAddress, StringComparison.OrdinalIgnoreCase))
                {
                    targetStore = s;
                    break;
                }
            }

            Assert.That(targetStore, Is.Not.Null,
                $"Mailbox store for '{TestConfig.EmailAddress}' not found. " +
                "Make sure Test 1 ran and Outlook has fully synced.");

            // 6 = rdoFolderInbox
            dynamic inbox = targetStore!.GetDefaultFolder(6);

            Assert.That(inbox,       Is.Not.Null,  "Inbox folder not found.");
            Assert.That((string)inbox.Name, Is.Not.Empty, "Inbox name is empty.");

            Console.WriteLine(
                $"  Inbox '{(string)inbox.Name}' found. " +
                $"Items: {(int)inbox.Items.Count}");
        }
    }
}