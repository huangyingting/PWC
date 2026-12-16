# Azure 公网暴露面清单（Public IP 与公网端点）

`Export-AzurePublicExposure.ps1` 会按订阅列表找出所有公网 IP，把每个 IP 和它的域名、对应的 Azure 资源一一对应起来，导出到一个 Excel 文件，并判断每一项是否能从公网访问。

脚本只读取配置和做 DNS 查询，不会修改资源，也不会向这些端点发送业务流量。

## 各类资源的公网 IP 从哪里来

脚本按 IP 是否专属、能否精确对应到资源，分四类查找：

| 类别 | 资源类型 | 怎么找到 IP |
| --- | --- | --- |
| 一、订阅里的 Public IP 资源（专属 IP） | 虚拟机(VM)、负载均衡(LB)前端、应用网关(AppGW)、VPN网关、ExpressRoute网关、NAT网关、Bastion、Azure防火墙、闲置Public IP、Public IP前缀；AKS 的 K8s LoadBalancer 服务 IP 和出站 IP；APIM（stv2）；托管资源组（Databricks、Synapse、托管应用等）里的 IP | 看 Public IP 资源挂在哪个资源上。AKS 节点资源组和其他托管资源组里的 IP 会归到所属服务 |
| 二、不是 Public IP 资源，但能通过接口查到（专属 IP） | VMSS 实例级公网 IP（包括 AKS 开启节点公网 IP）、vWAN 安全中心的 Azure 防火墙、vWAN VPN 网关、APIM（stv1 和多区域）、ASE、容器实例(ACI)、Container Apps 环境、Service Fabric 托管群集、ML 计算实例 | 调用对应服务的接口读取 IP |
| 三、域名解析出的平台地址（可能多个资源共用） | App Service（默认域名、自定义域名、SCM 域名）、存储账户（含辅助终结点）、Azure SQL、SQL 托管实例、MySQL/PostgreSQL（灵活服务器和单服务器）、Key Vault、Cosmos DB（含区域终结点和 Mongo/Cassandra/Gremlin/Table 终结点）、Redis、Event Hub、Service Bus、Azure Search、Cognitive Services、ML 工作区和在线终结点、ACR（含数据终结点）、AKS API Server、Container Apps、Logic Apps、Synapse、Databricks、HDInsight、Batch、Spring Apps、流量管理器、CDN、Log Analytics、Application Insights，以及其他带公网访问开关的资源（Event Grid、IoT Hub、SignalR、App Configuration、Automation、Notification Hubs 等） | 解析每个域名，记录当前的 IP |
| 四、订阅里公共 DNS 区域的记录 | 自定义域名 | 读取 A、AAAA、CNAME 和别名记录，再对应到 IP 和资源 |

PaaS 服务的 IP 属于平台，判断它是否对公网开放时，要看“公网访问”开关、防火墙规则和私有终结点。所以每类资源除了列出 IP，还会给出公网状态。

## 前提条件

- PowerShell 7
- Azure CLI，并已登录到 Azure China：

  ```powershell
  az cloud set --name AzureChinaCloud
  az login
  ```

- 对每个订阅至少有 **Reader** 权限。
- 建议安装 ImportExcel 模块，用来生成 `.xlsx` 文件。不需要安装 Office：

  ```powershell
  Install-Module ImportExcel -Scope CurrentUser
  ```

  如果没有安装，脚本会把每个工作表分别写成一个 CSV 文件，放在输出路径旁边的 `*-csv` 文件夹里。

## 使用步骤

1. 准备订阅列表。可以用现有脚本导出当前账号能访问的全部订阅，再删掉不需要的行：

   ```powershell
   .\Export-AccessibleSubscriptions.ps1 -OutputPath .\subscriptions.csv
   ```

   也可以手工准备，必须正好两列：

   ```csv
   SubscriptionName,SubscriptionId
   CN-AZ-ASR-0001,f1a8cb7d-91a8-4e36-a079-321438c6ef6a
   CN-AZ-ASR-0004,383664dd-a4be-45fa-83c1-68cc4d47cc87
   ```

2. 运行导出：

   ```powershell
   .\Export-AzurePublicExposure.ps1 `
       -InputPath .\subscriptions.csv `
       -OutputPath .\public-exposure.xlsx
   ```

   只查一个或几个订阅时，不用准备列表文件，直接用 `-SubscriptionId` 指定，多个订阅用逗号分隔。订阅名称会从 Azure CLI 登录信息中自动读取：

   ```powershell
   .\Export-AzurePublicExposure.ps1 `
       -SubscriptionId f1a8cb7d-91a8-4e36-a079-321438c6ef6a `
       -OutputPath .\asr-0001.xlsx

   .\Export-AzurePublicExposure.ps1 `
       -SubscriptionId f1a8cb7d-91a8-4e36-a079-321438c6ef6a, 383664dd-a4be-45fa-83c1-68cc4d47cc87
   ```

   `-InputPath` 和 `-SubscriptionId` 只能用其中一个。

3. 脚本默认会解析所有域名，解析方式按下面的顺序选第一个能用的：
   1. `-DnsServer` 指定的公网 DNS 服务器，默认 `223.5.5.5`
   2. `-DnsOverHttpsUrl` 指定的 DoH 服务，默认 `https://dns.alidns.com/resolve`。它走 HTTPS，公司网络屏蔽了 53 端口时也能用
   3. 本机的系统 DNS

   尽量不要用公司内网 DNS。如果内网配置了私有 DNS 区域，会返回私有终结点的内网地址，对照表里这类地址会标为“私有地址”。

   换一个 DNS 服务器：

   ```powershell
   .\Export-AzurePublicExposure.ps1 `
       -InputPath .\subscriptions.csv `
       -OutputPath .\public-exposure.xlsx `
       -DnsServer 114.114.114.114
   ```

   不需要解析域名时，加上 `-SkipDnsResolution`。这时对照表只包含 Public IP 资源、API 返回的 IP 和 DNS 区域里的 A 记录。

如果有订阅找不到或者查询失败，脚本会继续处理其他订阅，照常保存结果，最后返回错误。具体原因见“采集情况”和“错误明细”两个工作表。

## 调试日志和缓存

每次运行，脚本都会在输出文件旁边生成两样东西：

| 文件 | 内容 |
| --- | --- |
| `public-exposure.log` | 调试日志：每个步骤的开始和用时、每次 Resource Graph 查询的行数和用时、每次 REST 请求的状态码、用时和重试情况、DNS 解析方式和解析失败的域名。出现意外错误时，还会记下出错的步骤、行号和调用栈 |
| `public-exposure-cache\` | 缓存文件夹，包含 `meta.json`（订阅、租户、采集时间）、`resourcegraph.json`（Resource Graph 查询结果）、`rest.json`（REST 响应，包括失败的请求）和 `dns.json`（域名解析结果） |

日志位置可以用 `-LogPath` 指定，缓存位置可以用 `-CachePath` 指定。加上 `-Verbose` 后，调试信息也会显示在屏幕上。遇到问题时，请把日志文件发回来定位。

**用缓存重新生成 Excel**：修改脚本后，或者只想调整表格内容时，不需要重新登录 Azure，也不用重新采集：

```powershell
.\Export-AzurePublicExposure.ps1 `
    -FromCache .\public-exposure-cache `
    -OutputPath .\public-exposure-rebuilt.xlsx
```

这种方式不访问 Azure，几秒就能完成。缓存里没有的域名会实时解析；加上 `-SkipDnsResolution` 则不做解析。如果新版脚本需要缓存里没有的数据（比如新增的查询），这些项会列在“错误明细”里，提示重新采集。

缓存里包含订阅中资源的配置信息（不含密钥和访问令牌），请按客户数据妥善保管。

## Excel 里的工作表

| 工作表 | 内容 |
| --- | --- |
| 汇总-按服务 | 按“数据来源 + 服务类型”统计各公网状态的数量，可以直接和原有统计表对比 |
| 汇总-按订阅 | 同上，按订阅拆开 |
| 公网IP对照表 | 每个“公网 IP + 域名 + 资源”组合一行：IP 归属（Public IP 资源 / 平台地址 / 私有地址 / 外部地址）、域名及其来源、CNAME 链、服务类型、资源、公网状态、同IP资源数 |
| Public IP明细 | 每个专属公网 IP 一行（Public IP 资源、Public IP 前缀、VMSS 实例 IP、vWAN 平台 IP）：IP 来源、IP、SKU、DNS 名称、对应的服务和资源、开放的端口或监听器、后端目标、NSG 放通规则、防火墙 DNAT 规则、WAF、DDoS 保护 |
| 公网端点明细 | 每个 PaaS 资源一行（ML 在线终结点、计算实例、Batch 池等子资源也各占一行）：公网域名、公网 IP、每个域名的解析结果、公网访问开关、防火墙默认动作、IP 白名单、VNet 规则数、私有终结点数、出站 IP、所属托管服务 |
| 采集情况 | 每个订阅的采集结果、行数和去重后的公网 IP 数 |
| 错误明细 | 查询失败或读取配置失败的订阅和资源 |
| 说明 | 判断规则和已知限制 |

## 公网状态怎么判断

| 状态 | 含义 |
| --- | --- |
| 开放 | 任何公网地址都能连到该端点（可能仍然需要密钥或身份认证） |
| 受限 | 有公网端点，但只允许白名单 IP、服务标记、授权 IP 段，或者只允许“Azure 服务”访问 |
| 关闭 | 没有公网入站路径：已禁用公网访问、只允许 VNet 或私有终结点、内部模式，或者 NSG 没有对公网放通 |
| 仅出站 | IP 只用于出站，例如 NAT 网关、LB 出站规则、AKS 出站 IP |
| 闲置 | Public IP 没有关联任何资源，仍在计费 |
| 未分配IP | 已关联资源，但当前没有分配地址，例如使用动态 IP 的 VM 已停止 |
| 待确认 | 读取配置失败，或者资源类型无法自动判断，需要人工确认 |

“是否公网可访问”一列中，“开放”和“受限”记为“是”，其他记为“否”，和原有统计表的“是/否”口径一致。

几类服务的判断要点：

- **VM / VMSS 实例**：同时看网卡和子网上的 NSG，两层都放通才算开放。Standard SKU 的 Public IP 没有 NSG 时默认拒绝入站，Basic SKU 没有 NSG 时所有端口都开放。VMSS 用的是规模集网络配置里的 NSG。
- **负载均衡 / AKS**：有入站规则或 NAT 规则算开放，只有出站规则算仅出站。节点资源组（`MC_*`）里的 LB 和 IP 会归到对应的 AKS 集群，并按 `k8s-azure-service` 标签标出 K8s 服务。AKS 节点公网 IP 按节点 NSG 判断。
- **Azure 防火墙**：读取经典 NAT 规则和防火墙策略（包括父策略）里的 DNAT 规则。有指向这个 IP、来源为任意地址的规则算开放；只有限定来源的规则算受限；没有 DNAT 规则算仅出站。管理 IP 算关闭。
- **应用网关**：公网前端上有监听器算开放，同时列出监听端口、主机名、后端池和 WAF 状态。
- **App Service**：看公网访问开关、是否在内部 ASE 中，以及访问限制规则。“允许所有”算开放，只有特定来源的允许规则算受限。
- **SQL / MySQL / PostgreSQL / Synapse / Redis**：看防火墙规则。`0.0.0.0-255.255.255.255` 算开放，只有“允许 Azure 服务”（`0.0.0.0-0.0.0.0`）算受限，没有任何规则算关闭。Redis 没有防火墙规则时算开放。
- **Event Hub / Service Bus**：选了“选定网络”但没有添加任何 IP 或 VNet 规则时，平台仍然允许公网访问，所以算开放。
- **Container Apps**：没有入口或只允许内部访问算关闭；外部入口配了允许规则算受限；内部环境算关闭。
- **Logic Apps**：没有 HTTP 请求类触发器算关闭；配置了调用方 IP 限制算受限；否则算开放（调用 URL 带 SAS 签名）。
- **ML 工作区**：工作区、在线终结点、计算实例/群集分别判断。计算节点有公网 IP 时算受限，因为默认只允许 Azure ML/Batch 服务访问管理端口。
- **Log Analytics / Application Insights**：引入和查询的公网访问是分开设置的，任何一项开放就算开放。
- **其他服务**：资源有公网访问开关，或属于 Event Grid、IoT Hub、SignalR、App Configuration、Notification Hubs 等常见服务时，服务类型显示为“其他：资源类型”。判断时会读取常见的 IP 规则格式，比如 `networkAcls`、`networkRuleSet`、`inboundIpRules`、`ipFilterRules`。`publicNetworkAccess=false` 也算禁用。
- **托管资源组**：Databricks、Synapse、托管应用、Container Apps 等服务会在订阅里创建托管资源组。这些资源组里的 IP 和资源会在“所属服务”或“所属托管服务”列标出所属服务。

## 已知限制

- NSG 判断只统计允许规则，没有计算优先级更高的拒绝规则。需要精确结果时，请在门户中查看网卡的“有效安全规则”。
- AKS 服务的 `loadBalancerSourceRanges` 是通过节点 NSG 生效的，LB 行没有展开计算。
- 防火墙 DNAT 规则中，目标为 IP 组的情况不会展开 IP 组；规则集合组之间的优先级也没有计算。
- Batch 池节点的具体公网 IP 只能在 Batch 数据面查看，表里只说明池节点有没有公网 IP。
- 经典部署模型（ASM）资源只列出来，开放端口需要人工确认。
- 托管在第三方 DNS 上的自定义域名脚本看不到，除非它已经配置在 App Service、APIM、Container Apps 等服务上。
- PaaS 的平台公网 IP 和 DNS 解析结果只是当前值，平台维护时可能会变化。应以公网域名作为主要标识。
- 平台地址可能被多个资源（包括其他客户的资源）共用。“同IP资源数”只统计列表订阅里的资源。
- 域名解析只查 IPv4（A 记录）。按地域或位置返回不同地址的服务（例如流量管理器、CDN），只记录本次查询返回的地址。
- App Service 的通配符自定义域名（`*.example.com`）不做解析。私有 DNS 区域不在统计范围内。
