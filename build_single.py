# -*- coding: utf-8 -*-
"""生成高级网络规划与设计第一次作业 - 简单报告版"""
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

OUTPUT = r"./output/高级网络规划与设计/姓名-第一次作业.docx"

doc = Document()

# ===== 页面设置 =====
section = doc.sections[0]
section.page_width = Cm(21)
section.page_height = Cm(29.7)
section.top_margin = Cm(2.54)
section.bottom_margin = Cm(2.54)
section.left_margin = Cm(3.18)
section.right_margin = Cm(3.18)

# ===== 样式设置 =====
style = doc.styles['Normal']
font = style.font
font.name = '宋体'
font.size = Pt(12)  # 小四
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# 标题样式
h1_style = doc.styles['Heading 1']
h1_font = h1_style.font
h1_font.name = '黑体'
h1_font.size = Pt(16)
h1_font.bold = True
h1_style.element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')

h2_style = doc.styles['Heading 2']
h2_font = h2_style.font
h2_font.name = '宋体'
h2_font.size = Pt(12)
h2_font.bold = True
h2_style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

h3_style = doc.styles['Heading 3']
h3_font = h3_style.font
h3_font.name = '宋体'
h3_font.size = Pt(12)
h3_font.bold = True
h3_style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')


def add_para(text, bold=False, indent=False):
    """添加宋体小四段落"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)
    run.bold = bold
    if indent:
        p.paragraph_format.first_line_indent = Pt(24)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(6)
    return p


def add_code_box(code_text):
    """添加代码框（文本框）- 无背景色，Consolas字体"""
    # 在Word中插入一个带边框的表格模拟代码框
    table = doc.add_table(rows=1, cols=1)
    table.style = 'Table Grid'
    cell = table.cell(0, 0)
    
    # 清除单元格默认段落
    cell.paragraphs[0].clear()
    
    p = cell.paragraphs[0]
    run = p.add_run(code_text)
    run.font.name = 'Consolas'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Consolas')
    run.font.size = Pt(9)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    
    # 设置单元格边距
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    
    doc.add_paragraph()  # 空行


# ==================== 正文 ====================

# 标题 - 黑色加粗
h = doc.add_heading('', level=1)
run = h.add_run('X班-学号-姓名')
run.font.name = '黑体'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
run.font.size = Pt(16)
run.bold = True
run.font.color.rgb = RGBColor(0, 0, 0)

# 作业名称 - 宋体小四
p = doc.add_paragraph()
run = p.add_run('作业名称：题目一（综合架构设计）：某大型跨国制造企业计划对其现有的传统园区网络进行数字化转型改造。请为其设计一套基于"SDN（软件定义网络）+ VXLAN + 零信任架构"的新一代数据中心及园区网络方案。要求详细阐述：(1) 核心骨干网与接入层的拓扑设计及冗余机制；(2) VXLAN在解决跨数据中心二层互通及租户隔离中的具体应用；(3) 零信任架构如何在无边界网络中实现基于身份和上下文的动态访问控制；(4) 该方案在应对大规模物联网设备接入时的性能瓶颈及优化策略。')
run.font.name = '宋体'
run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
run.font.size = Pt(12)
run.bold = False
run.font.color.rgb = RGBColor(0, 0, 0)
p.paragraph_format.line_spacing = 1.5

# 作业内容 - 宋体小四加粗
h2 = doc.add_heading('作业内容：', level=2)
for run in h2.runs:
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.bold = True
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    run.font.size = Pt(12)

# ======== 答案部分 ========

add_para('本方案针对大型跨国制造企业的数字化转型需求，设计基于SDN+VXLAN+零信任架构的新一代数据中心及园区网络方案。方案以Spine-Leaf架构为核心骨干，通过VXLAN Overlay实现跨数据中心大二层互通与多租户隔离，结合零信任安全模型构建基于身份的动态访问控制体系，并在网络边缘引入边缘计算与协议优化策略应对大规模物联网接入挑战。', indent=True)

# ======== 一 ========
doc.add_heading('一、核心骨干网与接入层的拓扑设计及冗余机制', level=2)

doc.add_heading('1.1 整体拓扑架构', level=3)
add_para('采用基于BGP EVPN的Spine-Leaf（脊叶）架构取代传统三层树形拓扑。Spine层部署4台高性能交换机作为骨干核心，Leaf层按功能区域划分：数据中心Leaf、园区汇聚Leaf、DMZ Leaf和物联网接入Leaf。Spine与Leaf之间采用ECMP（等价多路径）全互联，消除生成树协议（STP）的带宽浪费，实现无阻塞东西向流量转发。', indent=True)
add_para('在数据中心侧，每台Leaf交换机双上联至所有Spine节点，形成Full-Mesh BGP邻居关系。园区接入层采用分层架构：核心层—汇聚层—接入层，各层级间采用双链路冗余互联。跨国分支机构通过专线（MPLS VPN）和SD-WAN隧道与企业总部数据中心互联，SD-WAN支持多链路智能选路（根据应用SLA策略自动切换MPLS/Internet/5G链路）。', indent=True)

doc.add_heading('1.2 冗余机制设计', level=3)
add_para('（1）设备级冗余：所有关键网络设备（Spine、Leaf、核心交换机、防火墙）均采用双机集群部署。Spine层采用4台设备2+2冗余，任意单台或多台Spine故障不影响业务转发。Leaf交换机采用MLAG（多机箱链路聚合）或Stack/iStack堆叠技术实现双活冗余，故障切换时间<50ms。', indent=True)
add_para('（2）链路级冗余：所有上联链路采用LACP动态链路聚合，跨机箱MLAG保障单台交换机故障时链路不中断。ECMP实现多路径负载分担，BFD（双向转发检测）实现毫秒级链路故障检测，配合BGP快速收敛。', indent=True)
add_para('（3）服务级冗余：出口防火墙采用Active-Active双活模式，VRRP/HSRP实现网关冗余。SDN控制器集群采用3节点Raft一致性协议部署，任意节点故障自动切换。DHCP/DNS等基础服务采用Anycast模式部署。', indent=True)

doc.add_heading('1.3 配置示例（BGP EVPN Underlay）', level=3)
add_code_box(
    '# Spine BGP配置示例\n'
    'router bgp 65001\n'
    '  bgp router-id 10.0.0.1\n'
    '  neighbor LEAF peer-group\n'
    '  neighbor LEAF remote-as 65001\n'
    '  neighbor LEAF update-source loopback 0\n'
    '  neighbor 10.0.1.1 peer-group LEAF\n'
    '  neighbor 10.0.1.2 peer-group LEAF\n'
    '  !\n'
    '  address-family l2vpn evpn\n'
    '    neighbor LEAF activate\n'
    '    neighbor LEAF route-reflector-client\n'
    '  exit-address-family'
)

# ======== 二 ========
doc.add_heading('二、VXLAN在跨数据中心二层互通及租户隔离中的应用', level=2)

doc.add_heading('2.1 VXLAN Overlay原理', level=3)
add_para('VXLAN（Virtual eXtensible LAN）采用MAC-in-UDP封装技术，在底层IP网络（Underlay）之上构建虚拟二层网络（Overlay）。每个VXLAN段由24位VNI（VXLAN Network Identifier）唯一标识，理论支持1600万个隔离网络，远超传统VLAN的4096限制，满足多租户大规模隔离需求。', indent=True)
add_para('VTEP（VXLAN Tunnel Endpoint）部署在Leaf交换机上，负责VXLAN报文的封装与解封装。虚拟机或容器的原始二层帧被封装在UDP报文中（目的端口4789），通过Underlay IP网络透明传输。控制面采用MP-BGP EVPN，通过Type-2路由（MAC/IP Advertisement）和Type-3路由（Inclusive Multicast）实现VTEP间MAC地址自动同步和BUM流量转发优化。', indent=True)

doc.add_heading('2.2 跨数据中心二层互通', level=3)
add_para('跨国制造企业的多个数据中心通过VXLAN隧道实现跨数据中心大二层网络互通。每个数据中心部署独立的VXLAN域，域间通过DCI（Data Center Interconnect）网关实现VXLAN隧道互通。DCI网关负责VNI映射与跨域路由通告，支持VMware vMotion跨数据中心热迁移，保障业务连续性。', indent=True)
add_para('为避免跨数据中心BUM流量泛洪，采用EVPN Type-3路由实现ARP抑制和头端复制优化：Leaf交换机通过EVPN自动学习远端VM的IP-MAC绑定，本地响应ARP请求，减少跨DC广播流量。同时在DCI链路上启用VXLAN隧道QoS策略，保障关键业务带宽。', indent=True)

doc.add_heading('2.3 多租户隔离策略', level=3)
add_para('通过VNI划分实现严格的租户网络隔离。为企业不同部门（生产部、研发部、财务部、管理层）分配独立VNI，每个VNI对应一个VRF（VPN路由转发实例），实现路由表和转发表的完全隔离。租户间通信需通过分布式防火墙或服务链引流至安全设备进行策略检查。', indent=True)
add_para('在两个数据中心之间，通过EVPN RT（Route Target）策略控制VNI路由的导入导出。例如，生产部VNI 10000的EVPN路由携带RT 65000:10000，仅在授权Leaf交换机间传播。跨租户流量默认拒绝，需明确的安全策略放行。', indent=True)

doc.add_heading('2.4 VXLAN EVPN配置示例', level=3)
add_code_box(
    '# Leaf交换机VXLAN EVPN配置\n'
    'interface Vxlan1\n'
    '  vxlan source-interface Loopback1\n'
    '  vxlan udp-port 4789\n'
    '  vxlan vlan 100 vni 10100\n'
    '  vxlan vlan 200 vni 10200\n'
    '!\n'
    'router bgp 65001\n'
    '  address-family l2vpn evpn\n'
    '    neighbor SPINE activate\n'
    '  address-family ipv4 vrf PROD\n'
    '    redistribute connected\n'
    '    redistribute static'
)

# ======== 三 ========
doc.add_heading('三、零信任架构在无边界网络中的动态访问控制', level=2)

doc.add_heading('3.1 零信任核心原则', level=3)
add_para('零信任架构（Zero Trust Architecture, ZTA）遵循"永不信任，始终验证"的基本原则，打破传统基于边界的安全模型。在无边界网络中，不存在默认的可信区域——无论是内网还是外网，所有访问请求都需要经过严格的身份认证、设备健康检查和动态授权。核心组件包括：策略引擎（PE）、策略管理器（PA）和策略执行点（PEP）。', indent=True)

doc.add_heading('3.2 基于身份的访问控制', level=3)
add_para('身份认证体系：部署统一的身份管理平台（如Azure AD/Okta），集成多因素认证（MFA），支持SAML 2.0、OAuth 2.0和OpenID Connect等标准协议。为每位员工、合作伙伴和设备分配唯一数字身份，基于RBAC（基于角色的访问控制）和ABAC（基于属性的访问控制）模型实现细粒度授权。', indent=True)
add_para('微隔离（Micro-Segmentation）：在VXLAN Overlay网络中通过分布式防火墙策略实现工作负载级别的微分段。利用SDN控制器下发精细化的安全策略（五元组+应用ID），将安全粒度从传统网段级（/24子网）缩小到单台虚拟机/容器级别。例如，仅允许ERP应用服务器与特定数据库实例通信，阻断任何非授权的横向移动。', indent=True)

doc.add_heading('3.3 基于上下文的动态访问控制', level=3)
add_para('动态风险评估引擎持续收集多维上下文信息——用户身份、设备安全姿态（是否安装EDR、补丁级别）、网络位置（办公室/远程/VPN）、访问时间、行为模式（异常登录地点/时间）以及资源敏感度——实时计算信任评分。信任评分低于阈值的访问请求自动触发增强认证（如二次MFA挑战）或直接拒绝。', indent=True)
add_para('持续认证与会话管理：访问授权不是一次性的，而是在整个会话期间持续监控用户行为。如检测到异常行为（如突然大批量数据下载、非工作时间的敏感操作），即时撤销访问令牌（Token），强制重新认证。对于制造企业OT（操作技术）环境，特权访问管理（PAM）系统记录和审计所有运维会话。', indent=True)

doc.add_heading('3.4 零信任策略示例（OPA/Rego语言）', level=3)
add_code_box(
    '# 零信任访问策略 - OPA Rego语言\n'
    'package zero_trust.access\n'
    '\n'
    'default allow = false\n'
    '\n'
    'allow {\n'
    '    input.user.role == "production_engineer"\n'
    '    input.device.risk_score < 3\n'
    '    input.device.edr_compliant == true\n'
    '    input.connection.geo in {"CN-SH","CN-SZ"}\n'
    '    input.time.hour >= 7\n'
    '    input.time.hour <= 20\n'
    '    input.resource.sensitivity <= "internal"\n'
    '}\n'
    '\n'
    'contain {\n'
    '    input.device.has_outdated_patches\n'
    '    not input.user.mfa_verified\n'
    '}'
)

# ======== 四 ========
doc.add_heading('四、大规模物联网设备接入的性能瓶颈及优化策略', level=2)

doc.add_heading('4.1 大规模IoT接入面临的挑战', level=3)
add_para('跨国制造企业的数字化转型将引入海量物联网设备：工业传感器（温度/振动/压力）、RFID标签、智能摄像头、AGV（自动导引车）、PLC控制器、环境监测设备等。以中等规模工厂估算，单厂区IoT设备数量可达5—10万，跨国企业全球设备总量可能超过100万。这给网络带来以下核心挑战：', indent=True)
add_para('（1）大规模设备认证与准入控制：海量设备的身份管理和初始接入认证开销巨大；', indent=True)
add_para('（2）协议多样性：IoT设备使用Modbus、OPC UA、MQTT、CoAP、LwM2M等协议需网关适配；', indent=True)
add_para('（3）ARP/MAC表项爆炸：大量IoT终端导致接入交换机MAC表项溢出；', indent=True)
add_para('（4）流量微突发：传感器高频采样（毫秒级上报）产生微突发流量冲击；', indent=True)
add_para('（5）实时性要求：工业控制类流量要求毫秒级低延迟、低抖动。', indent=True)

doc.add_heading('4.2 网络层优化策略', level=3)
add_para('IoT接入网关汇聚：在工厂车间部署IoT边缘网关，将海量IoT设备的非IP协议（如ZigBee、LoRa、Modbus RTU）转换为标准IP协议上报，同时承担协议适配、数据预处理和本地缓存功能。边缘网关作为VTEP接入VXLAN Overlay，将IoT流量封装至特定VNI，实现IoT流量与其他业务流量的逻辑隔离。', indent=True)
add_para('网络切片（Network Slicing）：基于SDN控制器为IoT流量创建虚拟专用切片，从物理网络资源（带宽、队列、TCAM表项）中分配独立份额，确保工业控制类流量的SLA。通过VXLAN DSCP映射实现端到端QoS：实时控制流量标记为EF（Expedited Forwarding），批量数据采集流量标记为AF（Assured Forwarding），管理类流量标记为BE（Best Effort）。', indent=True)

doc.add_heading('4.3 边缘计算与数据处理优化', level=3)
add_para('在接入层部署边缘计算节点（MEC），运行轻量化容器或K3s集群，在生产现场完成数据滤波、聚合和异常检测预处理。仅将聚合后的事件或异常数据上报中心平台，相比全量数据上传，可减少70%—90%的南北向（South-North）流量。边缘节点同时支持断网自治，网络中断时本地缓存数据，恢复后自动同步。', indent=True)
add_para('MQTT Broker集群化部署：采用分布式MQTT Broker（如EMQX集群），支持百万级IoT设备并发连接和每秒千万级消息吞吐。通过MQTT Topic规则引擎实现消息实时路由和数据持久化，避免设备直连核心数据库。Broker部署在DMZ区，通过VXLAN隧道将订阅消息安全发布至内部业务系统。', indent=True)

doc.add_heading('4.4 安全层面的IoT优化', level=3)
add_para('802.1X+NAC设备指纹识别：IoT设备接入网络时，通过MAC认证绕过（MAB）辅助802.1X，结合设备指纹技术（DHCP Option、HTTP User-Agent、TCP/IP栈指纹）自动识别设备类型。未识别或不符合安全基线的设备被自动划分到隔离VLAN/Quarantine VNI，限制其只能访问补丁管理系统。', indent=True)

doc.add_heading('4.5 IoT边缘网关MQTT配置示例', level=3)
add_code_box(
    '# MQTT Broker (EMQX) 集群配置\n'
    'mqtt {\n'
    '  port: 1883\n'
    '  ws_port: 8083\n'
    '  max_connections: 1000000\n'
    '  max_topic_alias: 65535\n'
    '}\n'
    '\n'
    '# 规则引擎 - 异常数据过滤并上云\n'
    'rule filter_anomaly {\n'
    '  sql: "SELECT * FROM \'factory/#/sensor\'\n'
    '       WHERE payload.temp > 80\n'
    '       OR payload.vibration > 5"\n'
    '  action {\n'
    '    type: bridge_kafka\n'
    '    topic: alarm_${topic}\n'
    '  }\n'
    '}'
)

# ======== 五、总结 ========
doc.add_heading('五、总结', level=2)
add_para('本方案通过SDN+VXLAN+零信任三大核心技术的深度融合，为跨国制造企业构建了敏捷、安全、可扩展的新一代网络架构。Spine-Leaf拓扑配合ECMP与MLAG提供毫秒级故障收敛能力；VXLAN EVPN Overlay打破物理网络限制，实现跨数据中心灵活的二层互通与精细化多租户隔离；零信任架构将安全从网络边界下沉到每一个身份与每一次访问会话；边缘计算与协议优化方案为百万级IoT设备接入提供了高性能底座。该架构具备良好的演进能力，可平滑支持未来5G、TSN（时间敏感网络）和AI驱动的智能化运维（AIOps）。', indent=True)

# ===== 保存 =====
doc.save(OUTPUT)
print(f"作业已生成: {OUTPUT}")
