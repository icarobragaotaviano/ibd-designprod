# CorelDRAW para Windows

[Baixe o ZIP com as 32 macros](../downloads/coreldraw-scripts.zip) e extraia a pasta `ibd`. Cada módulo VBA funciona sozinho. As ferramentas pedem as medidas e opções ao executar, usando as caixas do próprio VBA. Use **Cancelar** para sair antes de aplicar as escolhas.

## Instalar ou atualizar

1. No gerenciador de macros do CorelDRAW com VBA, crie ou abra o projeto `IBD.gms`. A pasta do ZIP contém os módulos. O projeto é criado no CorelDRAW.
2. Pressione **Alt+F11**. Se estiver atualizando, faça uma cópia do projeto e remova dele apenas os módulos antigos que vai substituir. Importar sobre uma cópia anterior pode criar módulos com nomes numerados.
3. Selecione o projeto **IBD** e use **Arquivo → Importar arquivo** para cada `.bas` desejado. Salve o projeto. No menu **Depurar**, compile o projeto.
4. No gerenciador de macros, execute a rotina sob **IBD**. Se havia atalhos para GlobalMacros, associe-os às novas macros. Se a peça padrão ainda criar um cartão sem perguntar, confira qual projeto o atalho executa.

## Escolher as medidas

| Macro | Como usar |
|---|---|
| CriarPecaPadrao e CriarPapelPadrao | Digite o número do formato. Para filtrar a lista, escreva parte do nome, como `etiqueta`, e depois informe o número exibido. Use `+` e `-` para navegar, `*` para limpar a busca ou `0` para digitar largura e altura. |
| Formato e destino | Com um documento aberto, escolha documento novo, página nova ou redimensionamento. Para peças, também pode criar um molde na página ativa. Escolha orientação, margem interna e sangria. Zero desativa as respectivas guias. |
| DeslocarExpandirContorno | Selecione arte vetorial. Digite `2,5` para deslocar para fora ou `-1.5` para dentro, em mm. Escolha cantos, espessura em pontos e cor CMYK. Se houver vários objetos, escolha um contorno único ou contornos individuais. Os originais são mantidos. |
| CriarMargemSeguranca | Informe a medida em mm ou inclua a unidade, por exemplo `1,25 cm`. Em documentos com várias páginas, escolha a ativa ou todas. |
| GuiasSelecao | Selecione a arte e informe a distância externa em mm. Zero coloca as guias nos limites da seleção. |
| CriarTextoDimensoesObjeto | Escolha unidade, posição, casas decimais, tamanho do texto e inclusão do traço. |

## Outras ferramentas

- **Máscaras e organização** — A máscara da página reúne a arte editável, visível e imprimível em um PowerClip. Remover máscaras pede confirmação e percorre todas as páginas. Ignora objetos bloqueados e camadas não editáveis. Organizar permite renomear páginas e separar objetos por tipo, o que pode mudar a ordem visual.
- **Cadernos e calendário** — Escolha número de páginas A5, pauta, grade, pontos ou miolo livre. Informe o ano do calendário. A estrutura de mesa permite definir face, base e aba.
- **Gabaritos e marcas** — Escolha o SVG no seletor de arquivos ou crie moldes com margem, sangria e lombada. Para marcas, selecione a arte e escolha distância, comprimento e vinco central.
- **Frente e verso e livretos** — Use páginas do mesmo tamanho, em pares ou ordem de leitura. A montagem usa a área de transferência e copia objetos visíveis, imprimíveis e editáveis. Escolha a grade e a virada ou o espaço para marcas de dobra.
- **Arte e faca** — Selecione uma curva fechada ou use a opção retangular com um grupo. Informe folha, margem, intervalo, quantidade e deslocamento. Impressão e corte inclui PDF e PLT.
- **Remendo** — Selecione a arte e informe a posição a partir do canto superior esquerdo, largura, altura e margem. A macro recorta uma cópia em outro documento.
- **Camada técnica e enobrecimento** — Selecione curvas fechadas. Na página, prepare um objeto de referência fora da seleção, em camada não imprimível, com preenchimento uniforme na tinta especial correta. Dê a ele o nome escolhido na macro, por exemplo CutContour ou Verniz. Confira o nome real da tinta no RIP.
- **Conferência e exportação de corte** — Selecione curvas e informe o diâmetro da fresa ou zero para plotter. O relatório indica caminhos abertos e possíveis duplicatas. A exportação exige curvas fechadas e permite SVG ou DXF.
- **Auditoria e preflight** — Defina cobertura de tinta e resolução mínima. O preflight digital pede o nome de um estilo PDF instalado. O rápido exige CDR salvo sem alterações e trabalha em cópia.
- **Exportação e PDF** — Escolha PNG, JPG ou PDF e as páginas desejadas. FecharPDF usa o documento inteiro e oferece texto em curvas e marcas. Algumas macros alteram as opções de publicação do documento.

Salve o arquivo antes de gerar relatórios ou exportações. Cada execução cria uma pasta IBD com data e hora ao lado do documento. A macro AbrirPastaScripts abre a pasta GMS do perfil.

## Conferência no CorelDRAW 2023 (24.3)

Para testar as três funções principais no aplicativo, importe [verificar-coreldraw-2023.bas](../tools/verificar-coreldraw-2023.bas) no mesmo projeto que `criar-peca-padrao.bas`, `margem-seguranca-guias.bas` e `deslocamento-expandir-contorno.bas`. Mantenha os nomes dos módulos de origem e execute **VerificarIBD2023**. O teste cria um documento novo, confere a página, conta as quatro guias e mede os contornos externo e interno de um quadrado. Ao final, exibe as etapas concluídas ou a primeira falha e deixa o documento aberto para inspeção. Esse módulo opcional fica fora do pacote de produção.

Teste numa cópia. Para verificar a instalação, execute CriarPecaPadrao e escolha o item 4, panfleto de 140 × 200 mm. Confira guias internas de 3,5 mm e sangria de 2 mm. Selecione um retângulo de 100 × 100 mm e aplique um deslocamento externo de 2 mm. As dimensões do caminho resultante sem o traço devem ser 104 × 104 mm.

A compilação no editor VBA e os testes de desenho, filtros e separação de cores dependem da versão instalada do CorelDRAW. Para gerar o pacote no repositório, execute `npm run catalog` e `node tools/build-plugin.mjs coreldraw-scripts`.
