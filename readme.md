# 📦 Motor de Cruzamento Entre Bases de Dados de Catálogos de AutoPeças

Um sistema feito para facilitar a vida do Analista de Catálogo que foca no tratamento de dados de similaridades. O objetivo principal é automatizar o fluxo de validação entre o cruzamento de informações entre as similidades apresentadas entre catálogos de produtos contra um banco de dados principal.

## 🎯 O Problema

Validar a similaridade entre peças no mercado automotivo é um desafio, levando em consideração que cada Catálogo IDEA, ou cada catálogo online, podem ter informações diferentes e entendimentos diferentes do que são ou não similares.

Fazer esse cruzamento manualmente é bastante passível de erro, se não analisado minuciosamente podem gerar dados duplicados ou com conflitos.

## 💡 A Solução

Este projeto resolve o problema de higienização criando um fluxo automatizado dentro do Excel que:
1. Recebe a base bruta de extração do fornecedor.
2. Compara os códigos similares com sua base de dados principal.
3. Classifica automaticamente cada item, separando o que está pronto para integrar do que exige auditoria humana.

### ⚙️ Funcionalidades e Fluxo de Trabalho

* **Validação de Base Atualizada (`AtualizarBase`):** Trava de segurança que impede o tratamento de dados sem que o usuário garanta estar utilizando o dump mais recente do banco de dados (CSV).
* **Pivotamento e Modelagem (`TratarSimilaridade`):** Transforma listas verticais de códigos em uma matriz horizontal estruturada por marcas, eliminando caracteres indesejados e mapeando as chaves de busca.
* **Motor de Classificação (`GerarSimilaridadeVerificada`):** Cruza a lista recebida com a base consolidada e classifica automaticamente o status de cada linha:
  * `NOVO` / `CADASTRADO` / `ATUALIZAÇÃO` / `PARCIAL (NOVO)`
  * `DUPLICADO` / `DIVERGENTES` (Sinalizados visualmente para auditoria)
* **Enriquecimento de Dados:** Puxa automaticamente informações da base central para os itens válidos (Dimensões, Aplicação, Tipo de Sistema, Linha: Leve/Pesada/Moto).
* **Isolamento de Exceções (`TabeladeRevisão`):** Filtra e exporta apenas as anomalias e divergências para uma aba separada, otimizada visualmente para a tomada de decisão do analista.
* **Geração de Layout de Integração (`TabelaGeralAtualizações`):** Compila os dados higienizados e aprovados em um layout padronizado, convertendo strings em IDs de sistema, pronto para ser importado pelo ERP.

## 🛠️ Tecnologias e Conceitos Aplicados

* **VBA (Visual Basic for Applications):** Automação de todo o fluxo de ETL (*Extract, Transform, Load*) local.
* **UI/UX no Excel:** Criação de interfaces de auditoria com formatação condicional, redimensionamento automático e painéis congelados para facilitar a vida do usuário final.

## 🚀 Como Utilizar

1. O projeto é acionado atráves da Ribbon Tratamento, onde cada macro está vinculada a um botão de controle.
2. O usuário inicia atualizando a base de dados principal (CSV).
3. Os dados brutos extraídos do catálogo IDEA são colados na aba "EXTRAÇÃO SIMILARIDADE" (Sem Nenhum Cabeçalho).
4. O usuário segue o fluxo lógico dos botões na interface.

## 🤝 Créditos e Agradecimentos

Este projeto foi desenvolvido com o auxílio e insights valiosos de profissionais que ajudaram a lapidar a regra de negócio e a estrutura do código:

* **[Gabriel Tavares]** - *Apoio principal na estruturação dos testes lógicos e regras de negócio* - [Conecte-se no LinkedIn](https://www.linkedin.com/in/link-da-pessoa/)
* **[Luis Nunes]** - *Desenvolvedor do código VBA e idealizador do projeto*