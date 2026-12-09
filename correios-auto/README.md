# Envios automáticos – Correios

Painel em Flask que puxa o rastreio direto da API oficial dos Correios, sem copiar nada à mão.

## O que faz
- **Puxa sozinho os envios** do cartão de postagem (API de Pré-postagem) e rastreia todos
- **Faturas**: consulta as faturas do contrato, **avisa quando chega fatura nova** (aviso no painel + pop-up do Windows se `pip install win11toast`), boleto e extrato em PDF
- **Dashboard**: em trânsito, entregues, atenção, **parados há X dias**, envios e custo por mês, por estado, faturas em aberto
- **Relatórios** em Excel escolhendo período, situação, loja, UF e as colunas
- Cadastro/edição de cada envio (loja, material, destinatário, frete, caixa, observação)
- Cola vários códigos de uma vez **ou importa a planilha .xlsx** → já rastreia tudo
- **Atualiza sozinho** os que estão em trânsito (padrão: a cada 60 min)
- Separa: em trânsito / entregues / **precisam de atenção** (aguardando retirada, devolvido, destinatário ausente)
- Histórico completo de cada objeto
- Envios por estado, total de frete + caixa
- **Cotação**: preço e prazo de SEDEX e PAC do contrato + endereço do CEP
- **Exportar para Excel** com um clique

## Como rodar
```bash
pip install flask requests openpyxl python-dotenv
copy .env.example .env      # (Windows)  — preencha o .env
python app.py
```
Abra http://localhost:5000. Sem o `.env` preenchido, roda em **modo demo** com dados fictícios.

## Credenciais
- `CORREIOS_USUARIO`: o login idCorreios (o CNPJ que aparece no Portal Postal)
- `CORREIOS_CODIGO_ACESSO`: gerado em https://cws.correios.com.br → menu ☰ → *Gestão de acesso a APIs*
- `CORREIOS_CARTAO`: cartão de postagem do contrato
- `CORREIOS_CONTRATO` e `CORREIOS_DR`: número do contrato e da DR/SE (usados nas faturas)

As APIs de Rastro, Preço, Prazo, **Faturas** e **Pré-postagem** precisam estar liberadas no contrato/cartão. Se der erro 401/403, peça ao gerente comercial dos Correios para vincular essas APIs ao cartão.
