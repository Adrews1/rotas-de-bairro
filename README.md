# Rotas de Bairro

Compare a distância e o tempo de viagem até destinos de uma planilha. O projeto nasceu de uma pergunta prática: entre os postinhos de uma lista, qual é mais fácil de alcançar saindo de casa?

## Experimentar no Windows

Extraia a pasta inteira do ZIP. Com Python 3 e o inicializador `py` instalados, abra **iniciar.bat** com dois cliques. Na primeira execução, o iniciador usa internet para instalar openpyxl em um ambiente isolado. O programa abre no seu navegador. Mantenha a janela do iniciador aberta durante o uso.

Use **Experimentar demonstração** para ordenar as três unidades fictícias, aplicar o tempo máximo e baixar o Excel. Nenhuma chave é necessária para essa demonstração, para gerenciar listas ou para importar planilhas.

## Consultar destinos reais

1. Envie um arquivo .xlsx com os títulos na primeira linha da aba. Há um modelo disponível na tela. Selecione a aba, indique as colunas de nome e endereço e confira a prévia. Número, bairro, cidade e observações são opcionais. Ajuste a cidade padrão quando necessário.
2. Informe o ponto de partida completo e escolha o transporte. Use uma chave pessoal de [openrouteservice / HeiGIT](https://account.heigit.org/). Consulte as condições e a cota da sua conta antes de usar. A aplicação mantém a chave apenas na sessão. Ao consultar, envia a origem e os endereços ao provedor.
3. Compare os trajetos. Confirme as sugestões quando houver várias correspondências. A tabela mostra o endereço reconhecido. Resultados pendentes vão para o final, inclusive com o filtro de tempo ativo. Para revisar um destino, use **Editar** e depois **Calcular este**.
4. O Excel contém as linhas visíveis na ordem atual, com distância em km, duração em minutos, situação, link de rota e uma aba com os parâmetros da consulta. Os links abrem o Google Maps e precisam de internet.
5. Em **Gerenciar destinos e listas salvas**, salve a lista pelo nome. Para atualizá-la, edite os destinos e salve com o mesmo nome. Os endereços dos destinos ficam em listas.sqlite3 no computador. A chave e o ponto de partida não são gravados nesse banco.

Os tempos são estimativas do serviço de rotas. Horários de atendimento, quando fornecidos, vêm da planilha.

## Desenvolvimento

Python 3, openpyxl, SQLite, HTML, CSS e JavaScript. O servidor local usa a biblioteca padrão do Python. Em macOS/Linux, em um ambiente virtual, instale as dependências com `pip install -r requirements.txt` e execute `python app.py`.

- app.py — servidor local, consulta de mapas, leitura/escrita de Excel e persistência.
- index.html — interface, mapeamento das colunas, filtros e revisão de destinos.
- exemplo.xlsx — modelo de entrada com pontos de referência ficticiamente nomeados, para testar a importação.

Dados de mapas © colaboradores do OpenStreetMap. Rotas © openrouteservice.org por HeiGIT.
