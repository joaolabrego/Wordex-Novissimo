# Validação desta entrega

Neste ambiente Linux, o SDK dotnet e Windows Forms não estão disponíveis. O executável Windows não foi compilado nem executado aqui.

O SQL da aplicação foi executado em SQLite real (Python sqlite3). Os seguintes testes passaram:
- criação das três tabelas e valores iniciais;
- escolha da versão de maior Id;
- alteração de versão não usada;
- bloqueio de versão duplicada;
- bloqueio de alteração, exclusão e desmarcação de versão utilizada;
- primeira licença e sequencial adicional;
- rejeição de lacuna no sequencial;
- rejeição de UUID duplicada, inclusive com variação de maiúsculas/minúsculas;
- rejeição de nome de parâmetro duplicado;
- rejeição de tipo fora da lista permitida.

Ainda precisam de homologação no Windows: compilação, interface, leitura WMI, DPAPI, emissão, criptografia, reemissão, exportação de material do verificador e posterior integração da API.
