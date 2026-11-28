using System;
using System.IO;

namespace PPTAddinSetup
{
    /// <summary>
    /// A/B 双槽管理器。
    /// 安装目录布局：
    ///   INSTALL\slots\A\  插件完整副本（槽 A）
    ///   INSTALL\slots\B\  插件完整副本（槽 B）
    ///   INSTALL\current.txt   内容 "A" 或 "B"，标记当前激活槽
    /// 更新只写入"非激活"槽，完成后切换指针并改写注册表 Manifest，
    /// 正在运行的 PowerPoint 仍使用旧槽文件，下次启动才加载新版本 → 无干扰更新。
    /// 旧槽保留，可一键回滚。
    /// </summary>
    internal class SlotManager
    {
        private readonly string _installDir;
        public string SlotsRoot { get { return Path.Combine(_installDir, "slots"); } }
        public string CurrentFile { get { return Path.Combine(_installDir, "current.txt"); } }
        public string VersionFile { get { return Path.Combine(_installDir, "version.txt"); } }

        public SlotManager(string installDir)
        {
            _installDir = installDir;
        }

        public string SlotPath(string slot)
        {
            return Path.Combine(SlotsRoot, slot);
        }

        public string VstoPath(string slot)
        {
            return Path.Combine(SlotPath(slot), "PowerPointAddIn.vsto");
        }

        /// <summary>读取当前激活槽，若无则默认 A。</summary>
        public string GetCurrentSlot()
        {
            try
            {
                if (File.Exists(CurrentFile))
                {
                    var s = File.ReadAllText(CurrentFile).Trim();
                    if (s == "A" || s == "B") return s;
                }
            }
            catch { }
            return "A";
        }

        public void SetCurrentSlot(string slot)
        {
            if (slot != "A" && slot != "B") throw new ArgumentException("slot must be A or B");
            File.WriteAllText(CurrentFile, slot);
        }

        public string GetInactiveSlot()
        {
            return GetCurrentSlot() == "A" ? "B" : "A";
        }

        public string GetCurrentVersion()
        {
            try
            {
                if (File.Exists(VersionFile)) return File.ReadAllText(VersionFile).Trim();
            }
            catch { }
            return "0.0.0.0";
        }

        public void WriteVersion(string version)
        {
            File.WriteAllText(VersionFile, version ?? "0.0.0.0");
        }

        /// <summary>确保 slots\A 与 slots\B 目录存在。</summary>
        public void EnsureSlotDirectories()
        {
            Directory.CreateDirectory(SlotPath("A"));
            Directory.CreateDirectory(SlotPath("B"));
        }

        /// <summary>把源目录（构建产物）完整复制到目标槽。复制前清空目标槽。</summary>
        public void CopyPackageToSlot(string sourceDir, string slot, Updater.ProgressCallback progress)
        {
            var target = SlotPath(slot);
            if (Directory.Exists(target)) Directory.Delete(target, true);
            Directory.CreateDirectory(target);
            Updater.CopyDirectoryRecursive(sourceDir, target, progress);
        }

        /// <summary>判断某槽是否存在可用的插件文件。</summary>
        public bool SlotIsUsable(string slot)
        {
            return File.Exists(VstoPath(slot)) &&
                   File.Exists(Path.Combine(SlotPath(slot), "PowerPointAddIn.dll"));
        }
    }
}
