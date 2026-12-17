# Azure 公网 IP 清单脚本使用说明（邮件）

**主题：Azure 公网 IP 清单脚本使用说明**

各位好，

附件中的脚本用来统计 Azure 中国区所有公网 IP 和它们对应的服务，结果导出为 Excel。脚本只读取配置，不会修改任何资源。

## 附件内容

- `Export-AzurePublicExposure.ps1.txt`：脚本
- `pwc-subscriptions.csv`：要统计的 23 个订阅
- `使用说明.md`：判断规则和各工作表的说明

## 准备

1. 安装 PowerShell 7 和 Azure CLI。
2. 安装 Excel 模块（不需要安装 Office）：

   ```powershell
   Install-Module ImportExcel -Scope CurrentUser
   ```

3. 解压附件，把 `Export-AzurePublicExposure.ps1.txt` 改名为 `Export-AzurePublicExposure.ps1`。如果运行时提示文件被阻止，先执行：

   ```powershell
   Unblock-File .\Export-AzurePublicExposure.ps1
   ```

4. 登录 Azure 中国区。账号需要对这些订阅有 Reader 权限：

   ```powershell
   az cloud set --name AzureChinaCloud
   az login
   ```

## 运行

在 PowerShell 7 中进入解压目录，执行：

```powershell
.\Export-AzurePublicExposure.ps1 `
    -InputPath .\pwc-subscriptions.csv `
    -OutputPath .\public-exposure.xlsx
```

只查一个或几个订阅时，用 `-SubscriptionId` 代替 `-InputPath`，多个订阅用逗号分隔：

```powershell
.\Export-AzurePublicExposure.ps1 -SubscriptionId <订阅ID1>, <订阅ID2>
```

## 结果

- `public-exposure.xlsx`：建议先看「公网IP对照表」和「汇总-按服务」两个工作表。
- `public-exposure.log` 和 `public-exposure-cache` 文件夹：运行日志和采集到的原始数据。

如有问题，请把 `.log` 文件和 `-cache` 文件夹一起打包发回。

谢谢！
