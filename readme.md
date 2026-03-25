# Sistema de Cruzamento de Similaridades Entre Catálogos de Autopeças

Um sistema feito para facilitar a vida do Analista de Catálogo que foca no tratamento de dados de similaridades. O objetivo principal é automatizar o fluxo de validação entre o cruzamento de informações entre as similidades apresentadas entre catálogos de produtos contra um banco de dados principal.

[![Criado Por Luis Nunes](https://img.shields.io/badge/Criado%20Por-Luis%20Nunes-black)](https://www.linkedin.com/in/luisgustavofn/)
![Version](https://img.shields.io/badge/Version-1.0.0-black)

---

## 🎯 O Problema

Validar a similaridade entre peças no mercado automotivo é um desafio, levando em consideração que cada Catálogo IDEA, ou cada catálogo online, podem ter informações diferentes e entendimentos diferentes do que são ou não similares.

Fazer esse cruzamento manualmente é bastante passível de erro, se não analisado minuciosamente podem gerar dados duplicados ou com conflitos.

---

## 💡 A Solução

Este projeto resolve o problema de higienização criando um fluxo automatizado dentro do Excel que:
1. Recebe a base bruta de extração do fornecedor.
2. Compara os códigos similares com sua base de dados principal.
3. Classifica automaticamente cada item, separando o que está pronto para integrar do que exige auditoria humana.

---

## Extração SQL
Importante sempre extrair **Nome da Marca, Código do Produto, Descrição do Produto, Nome Marca Similar, Código Similar do Produto**.

Exemplo Query:
```SQL
SELECT
	DISTINCT 'MARCA',
	A.NumeroProduto,
	A.DescricaoProduto,
	E.DescricaoFabricante,
	D.NumeroProdutoPesq
FROM
	PRODUTO A,
	PRODUTO_APLICACAO B,
	APLICACAO C,
	REFERENCIACRUZADA D,
	FABRICANTE E
WHERE
	AND A.CodigoProduto = B.CodigoProduto
	AND B.codigoaplicacao = C.codigoaplicacao
	AND A.CodigoProduto = D.CodigoProduto
	AND D.CodigoFabricante = E.CodigoFabricante
ORDER BY
	2 ASC
```
Exemplo Resultado:

| MARCA | NumeroProduto| DescricaoProduto| DescricaoFabricante| NumeroProdutoPesq |
| :--- | :--- | :--- | :--- | :--- |
| AUTOTOP | 035334 | REPARO DA JUNTA ELASTICA DIREÇÃO | CHEVROLET | 73445436C
| AUTOTOP | 035334 | REPARO DA JUNTA ELASTICA DIREÇÃO | FORD | 73445436C
| AUTOTOP | 035335| REPARO DA JUNTA ELASTICA DIREÇÃO | CHEVROLET | 73483347C

---

### ⚙️ Ferramentas e Fluxo de Trabalho
![Guia Personalizada](/Ribbon.png)
1. 📁 **AtualizarBase**: Garante base de dados principal sempre atualizada 
2. 📊 **TratarSimilaridade**: Transforma a extração da similaridade numa matriz de item por linha
3. 🔢 **TrazerParaSIMILARIDADE**: Traz a matriz para o local de analise oficial
4. 💾 **GerarSimilaridadeVerificada**: Classifica os itens e enriquece com os dados da base local
5. 📱 **TabeladeRevisão**: Cria nova aba apenas com os conflitos onde o Analista de Catálogo revisará
6. ⚡ **TabelaGeralAtualizações**: Cria nova aba com já com o layout pronto para importação

> O **Analista de Catálogo** inicia a análise justamente com as duas tabelas finais geradas, onde na **❌Tabela de Revisão** estão os itens que devem ser revisados antes de importar, e na **✅Tabela Geral de Atualizações** se encontram os itens prontos para importar. Segue Legenda da Classificação por item:
* ✅ **NOVO** = Item não cadastrado na base principal
* ✅ **CADASTRADO** = Item já cadastrado na base principal
* ✅ **ATUALIZAÇÃO** = Código da marca principal não cadastrado, similares já cadastrados
* ✅ **PARCIAL (NOVO)** = Código da marca principal não cadastrado, e ao menos um similar não cadastrado
* ❌ **DUPLICADO** = Item aparece como similar em mais de um produto
* ❌ **DIVERGENTE** = Item aparece como similar em mais tipo de produto (CSA)
* ❌ **DUPLICADO/DIVERGENTE** = Item aparece como similar em mais de um produto e mais de um tipo de produto (CSA)

---

## 🚀 Vantagens do Projeto
* ✅ Separação clara e automatizada entre dados prontos para importação, dos que necessitam de revisão humana
* ✅ Geração de Layout Padronizada (Evita falhas humanas)
---

## 🛠️ Tecnologias e Conceitos Aplicados

* **UI/UX do Excel:** Criação de interfaces de auditoria com formatação condicional, redimensionamento automático e painéis congelados para facilitar a vida do usuário final.
* **VBA (Visual Basic for Applications):** Automação de todo o fluxo de ETL.
* **Office RibbonX Editor:** Criação da Ribbon Personalizada **Tratamento**.

---

## 🤝 Créditos e Agradecimentos

Este projeto foi desenvolvido com o auxílio e insights valiosos de profissionais que ajudaram a lapidar a regra de negócio e a estrutura do código:

* **[Gabriel Tavares]** - *Apoio principal na estruturação dos testes lógicos e regras de negócio* - [Conecte-se no LinkedIn](https://www.linkedin.com/in/gabriel-tavares-8568701b5/)
* **[Fernando Andreu]** - *Desenvolvedor do Office RibbonX Editor, ferramenta utilizada no projeto* - [GitHub](https://github.com/fernandreu)
