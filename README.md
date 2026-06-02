--RESUME

* Apps Script (Code.gs) = backend/roteador — é o que roda
* GitHub (app.js, index.html) = frontend — servido pelo GitHub Pages
* URL do aplicativo: https://delmerpereira-code.github.io/capelania/
* URL do Apps Script: https://script.google.com/macros/s/AKfycbyU9YZ5aTr3oor26IyElApioM2nK15ifBY7xxPNlUiO7jS_tkAsvv97oj95X0XhFNkphQ/exec
* Planilha: 17U6MBGBF63jxObmBzRprtIr3I3nlDsbZEMJWC-mr0lo
* Aba Decisões: col J=Telefone (índice 9), col N=Semana (índice 13)

--ESTADO ATUAL (02/06/2026)

FUNCIONANDO:
✅ Login, Presença, Decisões (gravar, editar, excluir)
✅ Integração (gravar, listar, marcar integrado)
✅ Resumo de visitas (semana atual, ordem Dom→Sáb)
✅ Relatório Esta Semana (decisões, S/N, motivos, M/F)
✅ Relatório Histórico por integrador (mini gráfico verde/vermelho)
✅ Relatório Presença (grade ✅/❌ por membro/semana, ordem Dom→Sáb)
✅ Relatório Anual (gráfico barras Jan→Dez, tabela 2025/2026)
✅ Snapshot domingo 23h55 — salva Historico_Integ antes de apagar Integração
✅ callScript com fetch + retry automático (fix mobile)
✅ Editar decisão — preserva CarimboDataHora (col B) intacta

ABAS DA PLANILHA:
* Rel_Semana — fórmulas COUNTIFS (setupRelatorios() — feito ✅)
* Rel_Presenca — grade membro x semana (setupRelatorios() — feito ✅)
* Historico_Integ — gravado pelo snapshot toda semana (setupHistoricoInteg() — feito ✅)
* Anual — col A=Ano, col B-M = meses 0-11 (Jan-Dez)

PENDENTE / PRÓXIMOS PASSOS:
⏳ Testar editar/excluir decisões após correção do CarimboDataHora
