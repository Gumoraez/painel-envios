"""Chinês ao lado do português (painel bilíngue PT + 中文).

- zh_msg: tradução das mensagens de aviso (flash) do painel.
- zh_status: tradução dos status de rastreio dos Correios (texto que vem da API).
"""
import re

# (regex sobre a mensagem em português, tradução; {1}, {2}... = grupos capturados)
_MSGS = [
    (r"^Backup restaurado", "备份已恢复，请用原来的账号密码登录。"),
    (r"^Backup feito: (.+)", "备份完成：{1}"),
    (r"^Não consegui fazer o backup", "备份失败。"),
    (r"^Escolha um local válido para contar", "请选择要盘点的地点。"),
    (r"^Já existe uma contagem em andamento", "该地点已有进行中的盘点。"),
    (r"^Não consegui ler a planilha de estoque", "无法读取库存表。"),
    (r"^Contagem iniciada: (\d+)", "盘点已开始：共 {1} 种物料。"),
    (r"^Esta contagem não está mais aberta", "此盘点已不能修改。"),
    (r"^Contagem salva", "盘点已保存，可以稍后继续。"),
    (r"^Contagem enviada para aprovação: (\d+) diferença\(s\) encontrada\(s\) e (\d+) descarte", "盘点已提交审批：发现 {1} 处差异，{2} 项报废。"),
    (r"^Contagem enviada para aprovação: (\d+)", "盘点已提交审批：发现 {1} 处差异。"),
    (r"^Informe o motivo do descarte de: (.+)", "请填写报废原因：{1}"),
    (r"^Só o administrador pode aprovar", "只有管理员可以审批或退回盘点。"),
    (r"^Esta contagem não está aguardando", "此盘点不在待审批状态。"),
    (r"^Contagem devolvida para recontagem", "盘点已退回重新清点。"),
    (r"^Contagem descartada", "盘点已作废，表格未做任何调整。"),
    (r"^Não foi possível lançar os ajustes", "调整录入失败，请稍后重试。"),
    (r"^Inventário aprovado: (\d+)", "盘点已审批：{1} 项调整已录入表格。"),
    (r"^(\d+) envio\(s\) cadastrados e rastreados", "已登记并跟踪 {1} 个包裹。"),
    (r"^Escolha um arquivo \.xlsx", "请选择要导入的 .xlsx 文件。"),
    (r"^Não consegui ler o arquivo", "无法读取文件，请使用 .xlsx 表格。"),
    (r"^A planilha está vazia", "表格是空的。"),
    (r"^Portal Postal: lista completa de produtos aplicada em (\d+)", "Portal Postal：已为 {1} 个包裹更新完整物品清单。"),
    (r"^Não achei a coluna de código de rastreio", "找不到快递单号列（请使用“Rastreio”或“Código”作为表头）。"),
    (r"^(\d+) linha\(s\) importadas", "已从表格导入 {1} 行。"),
    (r"^(\d+) objeto\(s\) em trânsito atualizados", "已更新 {1} 个运输中的包裹。"),
    (r"^Planilha do Feishu: não consegui", "飞书表格：更新失败（请查看服务器日志）。"),
    (r"^Planilha do Feishu: (\d+) célula", "飞书表格：出库页已更新 {1} 个单元格。"),
    (r"^(\S+) removido\.$", "{1} 已删除。"),
    (r"^Dados do envio salvos", "包裹信息已保存。"),
    (r"^Recebimento não encontrado", "找不到该收货记录，或已核对过。"),
    (r"^Informe o motivo do cancelamento", "请填写取消原因。"),
    (r"^Recebimento (.+?) cancelado", "收货 {1} 已取消，没有录入表格。"),
    (r"^Nenhum item com quantidade", "没有填写数量的物品。如要全部拒收，请点“取消”。"),
    (r"^Não foi possível lançar", "录入表格失败，请稍后重试。"),
    (r"^Recebimento (.+?) confirmado: (\d+)", "收货 {1} 已确认：{2} 项物品已录入入库表。"),
    (r"^Escolha um ou mais arquivos XML", "请选择一个或多个发票 XML 文件。"),
    (r"^(\d+) nota\(s\) importada\(s\): (.+?)\.?$", "已导入 {1} 张发票：{2}。"),
    (r"^NF (\S+) \(.+\) já foi importada", "发票 {1} 之前已导入，没有重复导入。"),
    (r"^Arquivo ignorado", "文件已忽略：不是有效的电子发票（NF-e）。"),
    (r"^Nota não encontrada ou já decidida", "找不到该发票，或已处理过。"),
    (r"^NF (\S+) marcada como ignorada", "发票 {1} 已标记为忽略，不会录入。"),
    (r"^Escolha para onde o material", "请选择物料发往哪里。"),
    (r"^Nenhum item marcado", "没有勾选填写了名称和数量的物品。"),
    (r"^NF (\S+) liberada para a Matriz", "发票 {1} 已放行给总部。物料到达后点击“已到货，核对”。"),
    (r"^NF (\S+) liberada para a regional (\w+)", "发票 {1} 已放行给 {2} 分部。物料到达后点击“已到货，核对”。"),
    (r"^Nota não encontrada ou já está em conferência", "找不到该发票，或已在核对中。"),
    (r"^NF (\S+) foi para Recebimentos", "发票 {1} 已转到“收货”页面，请核对到货的物品。"),
    (r"^Relatório de (\S+) salvo", "{1} 的报告已保存。"),
    (r"^Escolha um mês válido", "请选择有效的月份。"),
    (r"^Muitas tentativas erradas", "错误次数过多，请 5 分钟后再试。"),
    (r"^Usuário ou senha incorretos", "用户名或密码错误。"),
    (r"^Usuário com 3\+ letras", "用户名至少 3 个字母，密码至少 8 个字符，且两次密码一致。"),
    (r"^Administrador criado", "管理员已创建，请用账号和密码登录。"),
    (r"^O usuário precisa ter pelo menos 3", "用户名至少需要 3 个字母。"),
    (r"^A senha precisa ter pelo menos 8", "密码至少需要 8 个字符。"),
    (r"^Escolha pelo menos uma região", "请为该用户至少选择一个区域或州。"),
    (r"^Você não pode tirar o seu próprio acesso", "不能取消你自己的管理员权限。"),
    (r"^Usuário (\S+) atualizado", "用户 {1} 已更新。"),
    (r"^Defina uma senha", "请为新用户设置密码。"),
    (r"^Usuário (\S+) criado", "用户 {1} 已创建。"),
    (r"^Já existe um usuário chamado (\S+)", "已存在名为 {1} 的用户。"),
    (r"^Você não pode excluir o seu próprio", "不能删除你自己的账号。"),
    (r"^Usuário excluído", "用户已删除。"),
    (r"^Pedido de acesso recusado", "已拒绝访问申请。"),
    (r"^Tire a foto da nota fiscal", "请拍摄发票（或收货单）照片后再确认收货。"),
    (r"^Foto muito grande \(máximo (\d+) MB\)", "照片太大（最大 {1} MB）。"),
    (r"^Envie a foto em JPG, PNG ou WEBP", "请上传 JPG、PNG 或 WEBP 格式的照片。"),
    (r"^Envie só 1 foto", "只需上传 1 张照片：发票照片。"),
    (r"^Escreva como o material vai sair", "请填写出库方式。"),
    (r"^Essa saída já foi registrada agora há pouco \((SR-\d+)\)", "该出库刚刚已登记（{1}），未重复录入。"),
    (r"^Informe para onde vai o material", "请填写物料去向（门店、分部或人员）。"),
    (r"^Informe quem levou ou retirou", "请填写带走或自取物料的人。"),
    (r"^Código de rastreio dos Correios inválido", "邮政单号无效（例：AB123456789BR）。"),
    (r"^Informe o nome da transportadora", "请填写物流公司名称。"),
    (r"^Não consegui ler o estoque agora", "暂时无法读取库存。"),
    (r"^Escolha pelo menos um material", "请至少选择一种物料并填写数量。"),
    (r"^Quantidade maior que o estoque: (.+)", "数量超过库存：{1}"),
    (r"^Não foi possível lançar na planilha", "无法录入表格。"),
    (r"^Saída (SR-\d+) registrada: (\d+) material\(is\) baixado\(s\) do estoque de (\S+)\.", "出库单 {1} 已登记：已从 {3} 库存扣减 {2} 种物料。"),
    (r"^Saída não encontrada ou já finalizada", "找不到该出库单，或已完成。"),
    (r"^Informe quem recebeu o material", "请填写收货人。"),
    (r"^Saída (SR-\d+) marcada como entregue", "出库单 {1} 已标记为送达。"),
    (r"^Saída (SR-\d+) cancelada: o material voltou para o estoque de (\S+)\.", "出库单 {1} 已取消：物料已退回 {2} 库存。"),
    (r"^As linhas da (SR-\d+) foram mexidas", "{1} 在表格中的行已被修改，请直接在飞书中调整。"),
    (r"^Não foi possível atualizar a planilha", "无法更新表格。"),
    (r"^Pedido enviado! O administrador vai te mandar", "申请已提交！管理员会发给你一个设置新密码的链接。"),
    (r"^Pedido enviado! Confira o seu e-mail", "申请已提交！请查看邮箱（包括垃圾邮件）。如几分钟内未收到，管理员会发给你链接。"),
    (r"^O envio de e-mail ainda não está configurado", "邮件发送尚未配置，请用密码登录。"),
    (r"^Se o e-mail estiver cadastrado, enviamos um código", "如果该邮箱已注册，我们已发送 6 位验证码，请同时查看垃圾邮件。"),
    (r"^Código errado ou vencido", "验证码错误或已过期，请检查邮箱或重新获取。"),
    (r"^Link de senha enviado para o e-mail de (.+)\.", "密码链接已发送至 {1} 的邮箱。"),
    (r"^Este link de senha é inválido", "此密码链接无效或已过期，请重新申请。"),
    (r"^Senha nova criada", "新密码已设置！请用邮箱和新密码登录。"),
    (r"^Usuário não encontrado ou bloqueado", "用户不存在或已停用。"),
    (r"^Acesso de (.+) aprovado", "已批准 {1} 的访问。"),
    (r"^Seu cadastro está aguardando", "您的注册正在等待管理员审批。"),
    (r"^Seu acesso está bloqueado", "您的账号已被停用，请联系管理员。"),
    (r"^Muitos cadastros feitos daqui", "此处注册次数过多，请稍后再试。"),
    (r"^Informe o seu nome completo", "请填写您的全名。"),
    (r"^Informe um e-mail válido", "请填写有效的邮箱。"),
    (r"^Escolha a sua região", "请选择您的区域。"),
    (r"^A senha precisa ter pelo menos 8", "密码至少需要 8 个字符。"),
    (r"^As duas senhas não são iguais", "两次输入的密码不一致。"),
    (r"^Já existe um cadastro com esse e-mail", "该邮箱已注册。"),
    (r"^Cadastro enviado", "注册已提交！管理员批准后，请用邮箱和密码登录。"),
]
_MSGS = [(re.compile(p), t) for p, t in _MSGS]


def zh_msg(msg):
    s = str(msg or "")
    for rx, t in _MSGS:
        m = rx.search(s)
        if m:
            for i, gtxt in enumerate(m.groups(), 1):
                t = t.replace("{%d}" % i, gtxt or "")
            return t
    return ""


# status dos Correios: (trecho em minúsculas, tradução) — o primeiro que bater vale
_STATUS = [
    ("desconsiderar a informação anterior", "请忽略上一条信息"),
    ("inconsistências no endereçamento", "地址信息有误"),
    ("ainda não chegou à unidade", "尚未到达网点"),
    ("conteúdo restrito", "内容受限或不能空运"),
    ("correção de rota", "路线调整中"),
    ("tentativa de entrega não efetuada", "派送未成功"),
    ("rastreio expirado", "已签收（跟踪已过期）"),
    ("entregue ao remetente", "已退回寄件人"),
    ("entregue", "已签收"),
    ("saiu para entrega", "派送中"),
    ("aguardando retirada", "待取件"),
    ("disponível para retirada", "待取件"),
    ("devolvido", "已退回寄件人"),
    ("devolução", "退回中"),
    ("remetente", "退回寄件人"),
    ("extraviado", "丢失"),
    ("roubado", "被盗"),
    ("recusado", "被拒收"),
    ("ausente", "投递未成功（收件人不在）"),
    ("não atendido", "投递未成功（无人接收）"),
    ("não entregue", "投递未成功"),
    ("endereço", "地址问题"),
    ("fiscaliza", "检查中"),
    ("transferência", "转运中"),
    ("trânsito", "运输中"),
    ("encaminhado", "运输中"),
    ("recebido na unidade", "已到达网点"),
    ("postado", "已寄出"),
    ("etiqueta", "已生成面单，未寄出"),
    ("aguardando", "等待中"),
]


def zh_status(status):
    s = str(status or "").lower()
    if not s:
        return "等待中"
    for k, t in _STATUS:
        if k in s:
            return t
    return ""


def registrar(app):
    app.add_template_filter(zh_msg, "zh_msg")
    app.add_template_filter(zh_status, "zh_status")
