/*
 * ====================================================================================
 * PROJECT: Legacy Data Mapper & Migrator
 * AUTHOR: Luiz Assis
 * 
 * DESCRIPTION:
 * This is the core logic class extracted from a larger Windows Forms application.
 * It demonstrates ETL patterns, bulk database updates using Dapper, SQL Transactions 
 * for safety (Rollback/Commit), and dynamic backup generation.
 * 
 * NOTE: 
 * Proprietary libraries (like EVOServicesLib), encryption keys, and specific 
 * client credentials have been mocked or removed to protect intellectual property.
 * This file is for portfolio demonstration purposes only and will not compile 
 * without its associated UI Designer file.
 * ====================================================================================
 */

using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Dapper;
using LHServicesLib;
using OfficeOpenXml;
using OfficeOpenXml.Style;

namespace DePara
{
    public partial class frmDePara : Form
    {
        #region VARIÁVEIS GLOBAIS E CONSTRUTOR

        // Variáveis Globais da Classe 
        private SqlConnection pDbMainDB = new SqlConnection();
        private string clienteConnectionString;
        private int clienteIdMainDB;
        private int clienteIdFilial;

        // Variáveis para Controle de Debug/Teste 
        private bool IsDebugging = false;
        private string ServidorDebug = @".\SQLEXPRESS"; // Usei @ para a string literal
        private string BancoDebug = "TESTE";
        private string FilialDebug = "1";

        public frmDePara()
        {
            InitializeComponent();
            // Define o caminho do arquivo de configuração para a biblioteca LHServicesLib
            General.gArquivoConfiguracao = Path.Combine(Application.StartupPath, "LHServices.ini");
        }

        private void frmDePara_Load(object sender, EventArgs e)
        {
            // Adiciona o texto "(Modo Teste)" ao título da janela quando o IsDebugging for true
            if (IsDebugging)
            {
                this.Text += " (Modo Teste)";
            }
        }

        private void btnClose_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        #endregion

        #region ETAPA 1: BUSCA DO CLIENTE E MIGRAÇÕES

        private void ConectaMainDB()
        {
            if (!File.Exists(General.gArquivoConfiguracao))
            {
                MessageBox.Show("Não foi possível encontrar o arquivo de configuração do sistema (LHServices.ini).", "Erro de Configuração", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string strDataSource = General.RecuperaConfig("MainDB", "DataSource");
            string strCatalog = General.RecuperaConfig("MainDB", "InitialCatalog");
            string strUserId = General.RecuperaConfig("MainDB", "UserId");
            string strPassword = General.RecuperaConfig("MainDB", "Password");

            if (string.IsNullOrEmpty(strDataSource) || string.IsNullOrEmpty(strCatalog) || string.IsNullOrEmpty(strUserId) || string.IsNullOrEmpty(strPassword))
            {
                MessageBox.Show("As configurações de conexão com o MainDB no arquivo LHServices.ini estão incompletas.", "Erro de Configuração", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            string strConnection = $"Persist Security Info=True; Server={strDataSource};Database={strCatalog};User ID={strUserId};Password={strPassword};MultipleActiveResultSets=true;";
            try
            {
                if (pDbMainDB.State != ConnectionState.Closed) pDbMainDB.Close();
                pDbMainDB.ConnectionString = strConnection;
                pDbMainDB.Open();
            }
            catch (SqlException ex)
            {
                MessageBox.Show($"Ocorreu um erro ao tentar conectar no servidor {strDataSource}.\n\nErro: {ex.Message}", "Erro de Conexão", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnBuscar_Click(object sender, EventArgs e)
		{
			txtNomeCliente.Text = "";
			txtFilial.Text = "";
			clienteConnectionString = "";

			string filtro = txtIdCliente.Text.Trim(); // txtIdMainDB renomeado

			if (string.IsNullOrWhiteSpace(filtro) || !int.TryParse(filtro, out int searchId))
			{
				MessageBox.Show("Please enter a valid numeric Client ID.", "Warning");
				return;
			}

			Cursor = Cursors.WaitCursor;
			try
			{				
				IsDebugging = true; // Força o modo de demonstração

				if (IsDebugging)
				{
					txtNomeCliente.Text = "Demo Fitness Center (PORTFOLIO MOCK)";
					txtFilial.Text = "1";
					clienteIdMainDB = searchId;
					clienteIdFilial = 1;

					// Usa o LocalDB (SQLEXPRESS) para quem baixar o seu repositório poder testar
					clienteConnectionString = $"Server=.\\SQLEXPRESS;Database=DemoDB;Trusted_Connection=True;";
					
					BuscarMigracoesDoCliente();
				}
				else
				{
					// Lógica de produção comentada/anonimizada para o repositório público
					/*
					string query = "SELECT Name, BranchId, DbServer, DbName, DbUser, DbPass FROM Config_Clients WHERE Id = @Id";
					using (SqlCommand dbCmd = new SqlCommand(query, pDbMainDB))
					{
						dbCmd.Parameters.AddWithValue("@Id", searchId);
						using (SqlDataReader reader = dbCmd.ExecuteReader())
						{
							if (reader.Read())
							{
								txtNomeCliente.Text = reader.GetString(0);
								// NOTA: Algoritmo de descriptografia proprietário removido.
								// string senha = DecryptPassword(reader.GetString(5)); 
							}
						}
					}
					*/
				}
			}
			catch (Exception ex)
			{
				MessageBox.Show("Error: " + ex.Message);
			}
			finally
			{
				Cursor = Cursors.Default;
			}
		}

        private void AplicarLogicaDeDebug()
        {
            if (IsDebugging)
            {
                clienteIdFilial = Convert.ToInt32(this.FilialDebug);
                clienteConnectionString = $"Server={ServidorDebug};Database={BancoDebug};Trusted_Connection=True;";

                txtFilial.Text = this.FilialDebug;
                if (!txtNomeCliente.Text.EndsWith("(TESTE)"))
                {
                    txtNomeCliente.Text += " (TESTE)";
                }
            }
        }

        private void BuscarMigracoesDoCliente()
        {
            gridMigracoes.DataSource = null;
            if (string.IsNullOrEmpty(clienteConnectionString) || clienteIdMainDB == 0) return;

            try
            {
                using (var connection = new SqlConnection(clienteConnectionString))
                {
                    string queryMigracoes = @"
                        SELECT
                            ID_CONFIG_MIGRACAO AS IdConfig,
                            NM_SISTEMA_ORIGEM AS SistemaOrigem,
                            DH_TERMINO AS DataTermino
                        FROM EVO_CONFIG_MIGRACAO
                        WHERE ID_CLIENTE_DESTINO = @IdMainDBParam
                          AND NM_SISTEMA_ORIGEM <> 'Planilha Template de Parametrização'
                        ORDER BY DH_TERMINO DESC";

                    var migracoes = connection.Query<MigracaoParaGridDTO>(queryMigracoes, new { IdMainDBParam = clienteIdMainDB }).ToList();
                    gridMigracoes.DataSource = migracoes;
                    AjustarColunasGrid();
                }
            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show($"Erro ao conectar ao banco do cliente: {sqlEx.Message}\n\nVerifique os dados de conexão e as regras de firewall.", "Erro de Conexão com Cliente");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Erro ao buscar histórico de migrações: \n" + ex.Message, "Erro");
            }
        }

        private void AjustarColunasGrid()
        {
            if (gridMigracoes.Rows.Count == 0) return;
            gridMigracoes.Columns["IdConfig"].HeaderText = "ID Migração";
            gridMigracoes.Columns["SistemaOrigem"].HeaderText = "Sistema Origem";
            gridMigracoes.Columns["DataTermino"].HeaderText = "Data de Término";
            gridMigracoes.Columns["IdConfig"].Width = 120;
            gridMigracoes.Columns["DataTermino"].Width = 140;
            gridMigracoes.Columns["DataTermino"].DefaultCellStyle.Format = "dd/MM/yyyy";
            gridMigracoes.Columns["SistemaOrigem"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        }

        #endregion

        #region ETAPA 2: EXPORTAÇÃO DE DADOS

        private void btnExportar_Click(object sender, EventArgs e)
        {
            if (gridMigracoes.SelectedRows.Count == 0)
            {
                MessageBox.Show("Por favor, selecione uma migração na lista para exportar.", "Ação Necessária");
                return;
            }
            if (!chkExpContratos.Checked && !chkExpoFuncionarios.Checked)
            {
                MessageBox.Show("Por favor, selecione pelo menos um item para exportar.", "Ação Necessária");
                return;
            }

            int idMigracaoSelecionada = Convert.ToInt32(gridMigracoes.SelectedRows[0].Cells["IdConfig"].Value);

            // Construção do nome do arquivo de forma dinâmica

            // 1. Pega as partes do nome
            string idMainDB = this.clienteIdMainDB.ToString();

            // Pega o nome do cliente e o prepara para ser usado em um nome de arquivo (remove espaços e caracteres inválidos)
            string nomeCliente = txtNomeCliente.Text.Replace(" (TESTE)", ""); // Remove o (TESTE) se houver
            string nomeClienteFormatado = string.Join("_", nomeCliente.Split(Path.GetInvalidFileNameChars()));

            // 2. Determina o sufixo com base nos checkboxes
            string sufixo = "";
            if (chkExpContratos.Checked && chkExpoFuncionarios.Checked)
            {
                sufixo = "contratos_funcionarios";
            }
            else if (chkExpContratos.Checked)
            {
                sufixo = "contratos";
            }
            else if (chkExpoFuncionarios.Checked)
            {
                sufixo = "funcionarios";
            }
            // 3. Monta o nome final do arquivo
            string nomeArquivoFinal = $"DE_PARA_{idMainDB}_{nomeClienteFormatado}_{sufixo}.xlsx";

            SaveFileDialog saveDialog = new SaveFileDialog
            {
                Filter = "Arquivo Excel (*.xlsx)|*.xlsx",
                Title = "Salvar Planilha DE/PARA",
                FileName = nomeArquivoFinal
            };

            if (saveDialog.ShowDialog() != DialogResult.OK) return;

            Cursor = Cursors.WaitCursor;
            try
            {
                using (var package = new ExcelPackage())
                {
                    using (var connection = new SqlConnection(this.clienteConnectionString))
                    {
                        string scriptDeteccao = "SELECT COUNT(1) FROM sys.Tables t INNER JOIN sys.All_Columns c ON c.Object_Id = t.Object_Id WHERE t.Name = 'CONTRATOS' AND c.Name = 'ID_CONFIG_MIGRACAO'";
                        int iRetorno = connection.ExecuteScalar<int>(scriptDeteccao);
                        bool modeloNovo = (iRetorno > 0);

                        if (chkExpContratos.Checked)
                        {
                            string queryEvo = modeloNovo ? GetQueryContratosNovo_Evo() : GetQueryContratosAntigo_Evo();
                            string queryMigrados = modeloNovo ? GetQueryContratosNovo_Migrados() : GetQueryContratosAntigo_Migrados();
                            var dadosEvo = connection.Query<ItemEvoDTO>(queryEvo, new { IdFilial = this.clienteIdFilial, IdMigracao = idMigracaoSelecionada }).ToList();
                            var dadosMigrados = connection.Query<ItemMigradoDTO>(queryMigrados, new { IdMigracao = idMigracaoSelecionada }).ToList();
                            MontarExcel(package, "DE_PARA_Contratos", "CONTRATOS EVO", "ID_CONTRATO_EVO", "DESCRICAO", dadosEvo, "CONTRATOS MIGRADOS", "ID_CONTRATO", "DESCRICAO", "ID_CONTRATO_EVO", dadosMigrados, true);
                        }

                        if (chkExpoFuncionarios.Checked)
                        {
                            // A detecção para funcionários precisa ser separada para casos de banco híbrido
                            string scriptDeteccaoFunc = "SELECT COUNT(1) FROM sys.Tables t INNER JOIN sys.All_Columns c ON c.Object_Id = t.Object_Id WHERE t.Name = 'FUNCIONARIOS' AND c.Name = 'ID_CONFIG_MIGRACAO'";
                            bool modeloNovoFunc = connection.ExecuteScalar<int>(scriptDeteccaoFunc) > 0;

                            string queryEvo = modeloNovoFunc ? GetQueryFuncionariosNovo_Evo() : GetQueryFuncionariosAntigo_Evo();
                            string queryMigrados = modeloNovoFunc ? GetQueryFuncionariosNovo_Migrados() : GetQueryFuncionariosAntigo_Migrados();
                            var dadosEvo = connection.Query<ItemEvoDTO>(queryEvo, new { IdFilial = this.clienteIdFilial, IdMigracao = idMigracaoSelecionada }).ToList();
                            var dadosMigrados = connection.Query<ItemMigradoDTO>(queryMigrados, new { IdMigracao = idMigracaoSelecionada }).ToList();
                            MontarExcel(package, "DE_PARA_Funcionarios", "FUNCIONARIOS EVO", "ID_FUNCIONARIO_EVO", "NOME", dadosEvo, "FUNCIONARIOS MIGRADOS", "ID_FUNCIONARIO", "NOME", "ID_FUNCIONARIO_EVO", dadosMigrados, false);
                        }
                    }

                    if (package.Workbook.Worksheets.Count > 0)
                    {
                        package.SaveAs(new FileInfo(saveDialog.FileName));
                        MessageBox.Show("Planilha gerada com sucesso!", "Exportação Concluída");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Erro ao gerar a planilha: " + ex.Message, "Erro");
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        #endregion

        #region Métodos de Suporte para Exportação

        private void MontarExcel(ExcelPackage package, string nomeAba,
                         string tituloEvo, string col1Evo, string col2Evo, List<ItemEvoDTO> dadosEvo,
                         string tituloMigrados, string col1Mig, string col2Mig, string col3Mig, List<ItemMigradoDTO> dadosMigrados,
                         bool incluirVigencia = false)
        {
            var ws = package.Workbook.Worksheets.Add(nomeAba);
            ws.View.ShowGridLines = false;

            ws.Cells["B1"].Value = tituloEvo;
            ws.Cells["A2"].Value = col1Evo;
            ws.Cells["B2"].Value = col2Evo;
            if (incluirVigencia) ws.Cells["C2"].Value = "VIGENCIA";

            ws.Cells["F1"].Value = tituloMigrados;
            ws.Cells["E2"].Value = col1Mig;
            ws.Cells["F2"].Value = col2Mig;
            if (incluirVigencia) ws.Cells["G2"].Value = "VIGENCIA";
            ws.Cells["H2"].Value = col3Mig;

            if (dadosEvo.Any()) ws.Cells["A3"].LoadFromCollection(dadosEvo, false);
            if (dadosMigrados.Any()) ws.Cells["E3"].LoadFromCollection(dadosMigrados, false);

            int ultimaLinha = Math.Max(dadosEvo.Count, dadosMigrados.Count) + 2;

            using (var range = ws.Cells["A1:C2, E1:H2"])
            {
                range.Style.Font.Bold = true;
                range.Style.Font.Color.SetColor(System.Drawing.Color.White);
                range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.DarkGray);
                range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
            }

            var tabelaEsquerda = ws.Cells[$"A1:C{ultimaLinha}"];
            tabelaEsquerda.Style.Border.Top.Style = ExcelBorderStyle.Thin;
            tabelaEsquerda.Style.Border.Left.Style = ExcelBorderStyle.Thin;
            tabelaEsquerda.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            tabelaEsquerda.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            tabelaEsquerda.Style.VerticalAlignment = ExcelVerticalAlignment.Center;

            var tabelaDireita = ws.Cells[$"E1:H{ultimaLinha}"];
            tabelaDireita.Style.Border.Top.Style = ExcelBorderStyle.Thin;
            tabelaDireita.Style.Border.Left.Style = ExcelBorderStyle.Thin;
            tabelaDireita.Style.Border.Right.Style = ExcelBorderStyle.Thin;
            tabelaDireita.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
            tabelaDireita.Style.VerticalAlignment = ExcelVerticalAlignment.Center;

            ws.Cells[$"A2:C{ultimaLinha}"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
            ws.Cells[$"E2:H{ultimaLinha}"].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

            if (dadosMigrados.Any())
            {
                var colunaVerde = ws.Cells[$"H3:H{ultimaLinha}"];
                colunaVerde.Style.Fill.PatternType = ExcelFillStyle.Solid;
                colunaVerde.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(198, 239, 206));
            }

            var colunaDescricaoEvo = ws.Cells[$"B3:B{ultimaLinha}"];
            var colunaDescricaoMigrado = ws.Cells[$"F3:F{ultimaLinha}"];
            colunaDescricaoEvo.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;
            colunaDescricaoMigrado.Style.HorizontalAlignment = ExcelHorizontalAlignment.Left;

            ws.Cells[ws.Dimension.Address].AutoFitColumns();
        }

        private string GetQueryContratosNovo_Evo() => @"
            SELECT ID_CONTRATO AS Id,
                   DESCRICAO,
                   VIGENCIA_DEFINIDA_VALOR_DIAS_MESES AS Vigencia
            FROM CONTRATOS
            WHERE ID_FILIAL = @IdFilial
              AND ID_CONFIG_MIGRACAO IS NULL
              AND ISNULL(FL_EXCLUIDO, 0) = 0
              AND ISNULL(FL_INATIVO, 0) = 0";

        private string GetQueryContratosNovo_Migrados() => @"
            SELECT ID_CONTRATO AS Id, 
                   DESCRICAO, 
                   VIGENCIA_DEFINIDA_VALOR_DIAS_MESES AS Vigencia, 
                   '' AS IdContratoEvo 
            FROM CONTRATOS 
            WHERE ID_CONFIG_MIGRACAO = @IdMigracao";

        private string GetQueryContratosAntigo_Evo() => @"
            SELECT ID_CONTRATO AS Id,
                   DESCRICAO,
                   VIGENCIA_DEFINIDA_VALOR_DIAS_MESES AS Vigencia
            FROM CONTRATOS
            WHERE ID_FILIAL = @IdFilial
              AND ID_CONTRATO NOT IN (
                  SELECT PK_DESTINO
                  FROM EVO_MIGRACAO
                  WHERE NM_TABELA = 'CONTRATOS'
                    AND ID_CONFIG_MIGRACAO = @IdMigracao
              )";

        private string GetQueryContratosAntigo_Migrados() => @"
            SELECT ID_CONTRATO AS Id, 
                   DESCRICAO, 
                   VIGENCIA_DEFINIDA_VALOR_DIAS_MESES AS Vigencia, 
                   '' AS IdContratoEvo 
            FROM CONTRATOS 
            WHERE ID_CONTRATO IN (
                SELECT PK_DESTINO 
                FROM EVO_MIGRACAO 
                WHERE NM_TABELA = 'CONTRATOS' 
                  AND ID_CONFIG_MIGRACAO = @IdMigracao
            )";

        private string GetQueryFuncionariosNovo_Evo() => @"
            SELECT ID_FUNCIONARIO AS Id,
                   NOME AS Descricao
            FROM FUNCIONARIOS
            WHERE ID_FILIAL = @IdFilial
              AND ID_CONFIG_MIGRACAO IS NULL
              AND ISNULL(FL_EXCLUIDO, 0) = 0
              AND ISNULL(FL_INATIVO, 0) = 0";

        private string GetQueryFuncionariosNovo_Migrados() => @"
            SELECT ID_FUNCIONARIO AS Id,
                   NOME AS Descricao,
                   '' AS IdContratoEvo
            FROM FUNCIONARIOS
            WHERE ID_CONFIG_MIGRACAO = @IdMigracao";

        private string GetQueryFuncionariosAntigo_Evo() => @"
            SELECT ID_FUNCIONARIO AS Id,
                   NOME AS Descricao
            FROM FUNCIONARIOS
            WHERE ID_FILIAL = @IdFilial
              AND ID_FUNCIONARIO NOT IN (
                  SELECT PK_DESTINO
                  FROM EVO_MIGRACAO
                  WHERE NM_TABELA = 'FUNCIONARIOS'
                    AND ID_CONFIG_MIGRACAO = @IdMigracao
              )";

        private string GetQueryFuncionariosAntigo_Migrados() => @"
            SELECT ID_FUNCIONARIO AS Id,
                   NOME AS Descricao,
                   '' AS IdContratoEvo
            FROM FUNCIONARIOS
            WHERE ID_FUNCIONARIO IN (
                SELECT PK_DESTINO
                FROM EVO_MIGRACAO
                WHERE NM_TABELA = 'FUNCIONARIOS'
                  AND ID_CONFIG_MIGRACAO = @IdMigracao
            )";

        #endregion

        #region ETAPA 3: IMPORTAÇÃO DE DADOS

        private void btnSelecionarArquivo_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Filter = "Arquivos Excel (*.xlsx)|*.xlsx";
                ofd.Title = "Selecione a planilha DE/PARA preenchida";

                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    txtArquivoExcel.Text = ofd.FileName;
                    btnProcessar.Enabled = false;
                    ValidarPlanilha(ofd.FileName);
                }
            }
        }

        private void ValidarPlanilha(string caminhoArquivo)
        {
            Cursor = Cursors.WaitCursor;
            btnProcessar.Enabled = false;

            try
            {
                var mapeamentosValidos = new List<DeParaMapeamento>();

                bool houveInconsistencias = false;

                var fileInfo = new FileInfo(caminhoArquivo);
                using (var package = new ExcelPackage(fileInfo))
                {
                    if (package.Workbook.Worksheets.Count < 1)
                    {
                        MessageBox.Show("O arquivo Excel selecionado não contém nenhuma planilha.", "Erro de Validação");
                        return;
                    }

                    var worksheet = package.Workbook.Worksheets[1];

                    //  ETAPA 1: Leitura e classificação de cada linha 
                    for (int row = 3; row <= worksheet.Dimension.End.Row; row++)
                    {
                        var idDeStr = worksheet.Cells[row, 5].Text;
                        var idParaStr = worksheet.Cells[row, 8].Text;

                        if (string.IsNullOrWhiteSpace(idDeStr) && string.IsNullOrWhiteSpace(idParaStr)) continue;

                        // Valida o ID de Origem primeiro
                        if (!int.TryParse(idDeStr, out int idDe))
                        {
                            if (!string.IsNullOrWhiteSpace(idDeStr)) houveInconsistencias = true;
                            continue; // Pula para a próxima linha se o ID de Origem for inválido
                        }

                        // valida o ID de Destino
                        if (int.TryParse(idParaStr, out int idPara))
                        {
                            // Se ambos são números, é um mapeamento válido.
                            mapeamentosValidos.Add(new DeParaMapeamento { IdDe = idDe, IdPara = idPara });
                        }
                        else
                        {
                            // FALHA: O ID de destino não é um número.
                            // Marca como inconsistência, mas apenas se o campo não estiver totalmente em branco.
                            if (!string.IsNullOrWhiteSpace(idParaStr))
                            {
                                houveInconsistencias = true;
                            }
                        }
                    }

                    //  ETAPA 2: Validação de Duplicatas (Apenas como aviso conforme pedido na reunião) 
                    var duplicatas = mapeamentosValidos
                        .GroupBy(m => m.IdPara)
                        .Where(g => g.Count() > 1)
                        .ToList();

                    var sbAvisos = new StringBuilder();

                    if (houveInconsistencias)
                    {
                        sbAvisos.AppendLine("- Foram identificadas inconsistências na planilha (linhas com valores vazios, textos ou formatos inválidos). Estas linhas serão ignoradas.");
                    }

                    if (duplicatas.Any())
                    {
                        sbAvisos.AppendLine();
                        sbAvisos.AppendLine("- AVISO DE DUPLICAÇÃO: Alguns IDs de destino foram usados mais de uma vez. Verifique os seguintes IDs:");
                        foreach (var grupo in duplicatas)
                        {
                            var idsDeOrigem = string.Join(", ", grupo.Select(g => g.IdDe));
                            sbAvisos.AppendLine($"  - ID de Destino '{grupo.Key}' foi usado para os IDs de Origem: {idsDeOrigem}.");
                        }
                    }

                    //  ETAPA 3: Exibição da Mensagem
                    if (sbAvisos.Length > 0)
                    {
                        sbAvisos.AppendLine("\nDeseja continuar com o processamento apenas dos mapeamentos válidos?");
                        DialogResult resultado = MessageBox.Show(sbAvisos.ToString(), "Avisos de Validação", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                        if (resultado == DialogResult.No)
                        {
                            return;
                        }
                    }

                    //  ETAPA 4: Conclusão 
                    if (mapeamentosValidos.Any())
                    {
                        MessageBox.Show($"Validação concluída.\n\n{mapeamentosValidos.Count} mapeamentos válidos estão prontos para serem processados.", "Validação OK");
                        btnProcessar.Enabled = true;
                    }
                    else
                    {
                        MessageBox.Show("Nenhum mapeamento válido foi encontrado para processar após a validação.", "Validação");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ocorreu um erro ao validar a planilha: \n" + ex.Message, "Erro Crítico");
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private void btnProcessar_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Você tem certeza que deseja aplicar as alterações? Esta ação modificará o banco de dados.", "Confirmação", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.No)
                return;

            Cursor = Cursors.WaitCursor;
            btnProcessar.Enabled = false;

            try
            {
                var fileInfo = new FileInfo(txtArquivoExcel.Text);
                using (var package = new ExcelPackage(fileInfo))
                {
                    if (package.Workbook.Worksheets.Count == 0)
                    {
                        MessageBox.Show("O arquivo Excel está vazio.", "Erro");
                        return;
                    }

                    using (var connection = new SqlConnection(this.clienteConnectionString))
                    {
                        connection.Open();

                        // 1. IDENTIFICAÇÃO E VALIDAÇÃO
                        bool temContratos = false;
                        bool temFuncionarios = false;
                        var processamentoQueue = new List<Tuple<string, List<DeParaMapeamento>, bool>>();
                        var linhasIgnoradas = new List<string>();

                        foreach (var ws in package.Workbook.Worksheets)
                        {
                            bool isFunc = ws.Name.ToUpper().Contains("FUNCIONARIO");
                            bool isContrato = ws.Name.ToUpper().Contains("CONTRATO");

                            if (!isFunc && !isContrato) continue;

                            if (isFunc) temFuncionarios = true;
                            if (isContrato) temContratos = true;

                            var dadosAba = LerDadosDeAba(ws);
                            if (!dadosAba.Any()) continue;

                            var idsPara = dadosAba.Select(x => x.IdPara).Distinct().ToList();

                            // Validação de Segurança (ID Ativo + Mesma Filial)
                            string sqlValidacao = isFunc
                                ? @"SELECT ID_FUNCIONARIO FROM FUNCIONARIOS WHERE ID_FUNCIONARIO IN @Ids AND ID_FILIAL = @IdFilial AND ISNULL(FL_INATIVO, 0) = 0 AND ISNULL(FL_EXCLUIDO, 0) = 0"
                                : @"SELECT ID_CONTRATO FROM CONTRATOS WHERE ID_CONTRATO IN @Ids AND ID_FILIAL = @IdFilial AND ISNULL(FL_INATIVO, 0) = 0 AND ISNULL(FL_EXCLUIDO, 0) = 0";

                            var idsPermitidos = new HashSet<int>(connection.Query<int>(sqlValidacao, new { Ids = idsPara, IdFilial = this.clienteIdFilial }));

                            var dadosValidosDestaAba = new List<DeParaMapeamento>();
                            foreach (var item in dadosAba)
                            {
                                if (!idsPermitidos.Contains(item.IdPara))
                                    linhasIgnoradas.Add($"Aba '{ws.Name}': De {item.IdDe} -> Para {item.IdPara} (Destino Inválido/Inativo/Outra Filial)");
                                else
                                    dadosValidosDestaAba.Add(item);
                            }

                            if (dadosValidosDestaAba.Any())
                                processamentoQueue.Add(new Tuple<string, List<DeParaMapeamento>, bool>(ws.Name, dadosValidosDestaAba, isFunc));
                        }

                        if (linhasIgnoradas.Any())
                        {
                            if (MessageBox.Show($"Atenção: {linhasIgnoradas.Count} registros IGNORADOS por segurança.\nDeseja continuar com os válidos?", "Validação", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.No) return;
                        }

                        if (!processamentoQueue.Any())
                        {
                            MessageBox.Show("Nenhum dado válido restou para processar.", "Aviso");
                            return;
                        }

                        // 2. BACKUPS (Incluindo RECEBIMENTOS conforme pedido do Lucas)
                        string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmm");
                        string bkPrefix = $"_BK_DEPARA_{timestamp}";

                        try
                        {
                            if (temContratos)
                            {
                                connection.Execute($"SELECT * INTO {bkPrefix}_CLIENTES_CONTRATOS FROM CLIENTES_CONTRATOS");
                                connection.Execute($"SELECT * INTO {bkPrefix}_VENDAS_ITENS FROM VENDAS_ITENS");
                                connection.Execute($"SELECT * INTO {bkPrefix}_CONTRATOS FROM CONTRATOS");
                            }
                            if (temFuncionarios)
                            {
                                connection.Execute($"IF OBJECT_ID('{bkPrefix}_CLIENTES') IS NULL SELECT * INTO {bkPrefix}_CLIENTES FROM CLIENTES");
                                connection.Execute($"IF OBJECT_ID('{bkPrefix}_VENDAS') IS NULL SELECT * INTO {bkPrefix}_VENDAS FROM VENDAS");

                                // Backup de Recebimentos se a tabela existir
                                connection.Execute($"IF OBJECT_ID('RECEBIMENTOS') IS NOT NULL AND OBJECT_ID('{bkPrefix}_RECEBIMENTOS') IS NULL SELECT * INTO {bkPrefix}_RECEBIMENTOS FROM RECEBIMENTOS");

                                var checkFunc = connection.ExecuteScalar<int>("SELECT COUNT(1) FROM sys.Tables WHERE Name = 'FUNCIONARIOS'");
                                if (checkFunc > 0) connection.Execute($"SELECT * INTO {bkPrefix}_FUNCIONARIOS FROM FUNCIONARIOS");
                            }
                        }
                        catch (SqlException) { }

                        // 3. PROCESSAMENTO
                        using (var transaction = connection.BeginTransaction())
                        {
                            try
                            {
                                StringBuilder sbFinal = new StringBuilder();
                                sbFinal.AppendLine("Resumo das alterações realizadas no banco de dados:");
                                sbFinal.AppendLine();

                                foreach (var tarefa in processamentoQueue)
                                {
                                    string nomeAba = tarefa.Item1;
                                    var dados = tarefa.Item2;
                                    bool isFunc = tarefa.Item3;

                                    connection.Execute("IF OBJECT_ID('tempdb..#Depara') IS NOT NULL DROP TABLE #Depara", transaction: transaction);
                                    connection.Execute("CREATE TABLE #Depara (ID_DE INT PRIMARY KEY, ID_PARA INT)", transaction: transaction);
                                    connection.Execute("INSERT INTO #Depara (ID_DE, ID_PARA) VALUES (@IdDe, @IdPara)", dados, transaction: transaction);

                                    sbFinal.AppendLine($"--- Aba Processada: {nomeAba} ---");

                                    if (isFunc)
                                    {
                                        // --- UPDATE CLIENTES (Responsável e Professor) - APENAS NÃO EXCLUÍDOS ---
                                        string sqlCli = @"
                                            UPDATE c SET 
                                                c.ID_FUNCIONARIO_RESPONSAVEL = CASE WHEN c.ID_FUNCIONARIO_RESPONSAVEL = de.ID_DE THEN de.ID_PARA ELSE c.ID_FUNCIONARIO_RESPONSAVEL END,
                                                c.ID_FUNCIONARIO_RESPONSAVEL_PROFESSOR = CASE WHEN c.ID_FUNCIONARIO_RESPONSAVEL_PROFESSOR = de.ID_DE THEN de.ID_PARA ELSE c.ID_FUNCIONARIO_RESPONSAVEL_PROFESSOR END
                                            FROM CLIENTES c 
                                            INNER JOIN #Depara de ON (c.ID_FUNCIONARIO_RESPONSAVEL = de.ID_DE OR c.ID_FUNCIONARIO_RESPONSAVEL_PROFESSOR = de.ID_DE)
                                            WHERE c.ID_FILIAL = @IdFilial
                                              AND ISNULL(c.FL_EXCLUIDO, 0) = 0";

                                        int l1 = connection.Execute(sqlCli, new { IdFilial = this.clienteIdFilial }, transaction: transaction);

                                        // --- UPDATE VENDAS (Vendedor) - APENAS VENDAS NÃO EXCLUÍDAS ---
                                        string sqlVendas = @"
                                            UPDATE v SET 
                                                v.ID_FUNCIONARIO = CASE WHEN v.ID_FUNCIONARIO = de.ID_DE THEN de.ID_PARA ELSE v.ID_FUNCIONARIO END,
                                                v.ID_FUNCIONARIO_VENDA = CASE WHEN v.ID_FUNCIONARIO_VENDA = de.ID_DE THEN de.ID_PARA ELSE v.ID_FUNCIONARIO_VENDA END
                                            FROM VENDAS v 
                                            INNER JOIN #Depara de ON (v.ID_FUNCIONARIO = de.ID_DE OR v.ID_FUNCIONARIO_VENDA = de.ID_DE)
                                            WHERE v.ID_FILIAL = @IdFilial
                                              AND ISNULL(v.FL_EXCLUIDO, 0) = 0";

                                        int l2 = connection.Execute(sqlVendas, new { IdFilial = this.clienteIdFilial }, transaction: transaction);

                                        sbFinal.AppendLine($"CLIENTES (Ativos - Responsáveis): {l1} alterados.");
                                        sbFinal.AppendLine($"VENDAS (Ativas - Vendedores): {l2} alterados.");

                                        // --- UPDATE RECEBIMENTOS - APENAS NÃO CANCELADOS ---
                                        int lRec = 0;
                                        int existeRecebimentos = connection.ExecuteScalar<int>("SELECT COUNT(1) FROM sys.Tables WHERE Name = 'RECEBIMENTOS'", transaction: transaction);

                                        if (existeRecebimentos > 0)
                                        {
                                            bool temColReceb = connection.ExecuteScalar<int>("SELECT COUNT(1) FROM sys.Columns WHERE Name = 'ID_FUNCIONARIO_RECEBIMENTO' AND Object_ID = Object_ID('RECEBIMENTOS')", transaction: transaction) > 0;
                                            bool temColPagador = connection.ExecuteScalar<int>("SELECT COUNT(1) FROM sys.Columns WHERE Name = 'ID_FUNCIONARIO_PAGADOR' AND Object_ID = Object_ID('RECEBIMENTOS')", transaction: transaction) > 0;

                                            if (temColReceb || temColPagador)
                                            {
                                                string sqlRec = "UPDATE r SET ";
                                                List<string> sets = new List<string>();
                                                string joinClause = "";

                                                if (temColReceb)
                                                {
                                                    sets.Add("r.ID_FUNCIONARIO_RECEBIMENTO = CASE WHEN r.ID_FUNCIONARIO_RECEBIMENTO = de.ID_DE THEN de.ID_PARA ELSE r.ID_FUNCIONARIO_RECEBIMENTO END");
                                                    joinClause += "r.ID_FUNCIONARIO_RECEBIMENTO = de.ID_DE";
                                                }
                                                if (temColPagador)
                                                {
                                                    sets.Add("r.ID_FUNCIONARIO_PAGADOR = CASE WHEN r.ID_FUNCIONARIO_PAGADOR = de.ID_DE THEN de.ID_PARA ELSE r.ID_FUNCIONARIO_PAGADOR END");
                                                    if (joinClause != "") joinClause += " OR ";
                                                    joinClause += "r.ID_FUNCIONARIO_PAGADOR = de.ID_DE";
                                                }

                                                sqlRec += string.Join(", ", sets);

                                                sqlRec += $" FROM RECEBIMENTOS r INNER JOIN #Depara de ON ({joinClause}) ";
                                                sqlRec += " INNER JOIN VENDAS v ON r.ID_VENDA = v.ID_VENDA ";
                                                sqlRec += " WHERE v.ID_FILIAL = @IdFilial AND ISNULL(r.FL_CANCELADO, 0) = 0";

                                                lRec = connection.Execute(sqlRec, new { IdFilial = this.clienteIdFilial }, transaction: transaction);
                                                sbFinal.AppendLine($"RECEBIMENTOS (Ativos): {lRec} alterados.");
                                            }
                                        }

                                        if (chkInativarRegistros.Checked)
                                        {
                                            int l3 = connection.Execute("UPDATE FUNCIONARIOS SET FL_INATIVO = 1 WHERE ID_FILIAL = @IdFilial AND ID_FUNCIONARIO IN (SELECT ID_DE FROM #Depara)", new { IdFilial = this.clienteIdFilial }, transaction: transaction);
                                            sbFinal.AppendLine($"Funcionários Inativados: {l3}");
                                        }
                                    }
                                    else
                                    {
                                        // --- CONTRATOS (COM FILTRO RESTRITO PARA ATIVOS) ---
                                        string sqlCC = @"
                                            UPDATE cc SET cc.ID_CONTRATO = de.ID_PARA, cc.DS_CONTRATO = pn.DESCRICAO, cc.TEMPO_SUSPENSAO = pn.TEMPO_SUSPENSAO, cc.QTDE_SUSPENSOES = pn.QTDE_SUSPENSOES 
                                            FROM CLIENTES_CONTRATOS cc 
                                            INNER JOIN #Depara de ON cc.ID_CONTRATO = de.ID_DE 
                                            INNER JOIN CONTRATOS pn ON pn.ID_CONTRATO = de.ID_PARA 
                                            INNER JOIN CLIENTES cli ON cc.ID_CLIENTE = cli.ID_CLIENTE 
                                            WHERE cli.ID_FILIAL = @IdFilial
                                              AND (cc.FIM >= CAST(GETDATE() AS DATE) OR cc.FIM IS NULL)
                                              AND ISNULL(cc.FL_CANCELADO, 0) = 0";

                                        int l1 = connection.Execute(sqlCC, new { IdFilial = this.clienteIdFilial }, transaction: transaction);

                                        // Atualiza Itens de Venda atrelando APENAS aos contratos ativos
                                        string sqlVI = @"
                                            UPDATE vi SET vi.ID_CONTRATO = de.ID_PARA, vi.ITEM = pn.DESCRICAO, vi.DESCRICAO = 'Contrato: ' + pn.DESCRICAO 
                                            FROM VENDAS_ITENS vi 
                                            INNER JOIN #Depara de ON vi.ID_CONTRATO = de.ID_DE 
                                            INNER JOIN CONTRATOS pn ON pn.ID_CONTRATO = de.ID_PARA 
                                            INNER JOIN VENDAS v ON vi.ID_VENDA = v.ID_VENDA 
                                            INNER JOIN CLIENTES_CONTRATOS cc ON vi.ID_ITEM_VENDA = cc.ID_ITEM_VENDA
                                            WHERE v.ID_FILIAL = @IdFilial
                                              AND (cc.FIM >= CAST(GETDATE() AS DATE) OR cc.FIM IS NULL)
                                              AND ISNULL(cc.FL_CANCELADO, 0) = 0";

                                        int l2 = connection.Execute(sqlVI, new { IdFilial = this.clienteIdFilial }, transaction: transaction);

                                        sbFinal.AppendLine($"CLIENTES_CONTRATOS (Ativos): {l1} alterados.");
                                        sbFinal.AppendLine($"VENDAS_ITENS (Ativos): {l2} alterados.");

                                        if (chkInativarRegistros.Checked)
                                        {
                                            int l3 = connection.Execute("UPDATE CONTRATOS SET FL_INATIVO = 1 WHERE ID_FILIAL = @IdFilial AND ID_CONTRATO IN (SELECT ID_DE FROM #Depara)", new { IdFilial = this.clienteIdFilial }, transaction: transaction);
                                            sbFinal.AppendLine($"Contratos Inativados: {l3}");
                                        }
                                    }
                                    sbFinal.AppendLine();
                                }

                                // === MUDANÇA AQUI: BACKUP NO FINAL DA MENSAGEM ===
                                sbFinal.AppendLine("--------------------------------------------------");
                                sbFinal.AppendLine("📦 Tabelas de Backup geradas por segurança:");
                                sbFinal.AppendLine($"{bkPrefix}...");

                                transaction.Commit();

                                // === TÍTULO DA CAIXA MUDADO AQUI ===
                                MessageBox.Show(sbFinal.ToString(), "Processamento Realizado com Sucesso", MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            catch (Exception)
                            {
                                transaction.Rollback();
                                throw;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Erro Crítico: " + ex.Message, "Erro");
            }
            finally
            {
                btnProcessar.Enabled = true;
                Cursor = Cursors.Default;
            }
        }

        private List<DeParaMapeamento> LerDadosDeAba(ExcelWorksheet worksheet)
        {
            var lista = new List<DeParaMapeamento>();
            if (worksheet == null || worksheet.Dimension == null) return lista;

            int startRow = 3;
            for (int row = startRow; row <= worksheet.Dimension.End.Row; row++)
            {
                // Lê as colunas E (5) e H (8) do arquivo excel
                var idDeStr = worksheet.Cells[row, 5].Text;
                var idParaStr = worksheet.Cells[row, 8].Text;

                if (int.TryParse(idDeStr, out int idDe) && int.TryParse(idParaStr, out int idPara))
                {
                    lista.Add(new DeParaMapeamento { IdDe = idDe, IdPara = idPara });
                }
            }
            return lista;
        }

        private List<DeParaMapeamento> LerDadosDeParaDoExcel(string caminhoArquivo)
        {
            var mapeamentos = new List<DeParaMapeamento>();
            var fileInfo = new FileInfo(caminhoArquivo);

            using (var package = new ExcelPackage(fileInfo))
            {
                var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                if (worksheet == null) return mapeamentos;

                int startRow = 3;
                for (int row = startRow; row <= worksheet.Dimension.End.Row; row++)
                {
                    var idDeStr = worksheet.Cells[row, 5].Text; // Coluna E
                    var idParaStr = worksheet.Cells[row, 8].Text; // Coluna H

                    if (int.TryParse(idDeStr, out int idDe) && int.TryParse(idParaStr, out int idPara))
                    {
                        mapeamentos.Add(new DeParaMapeamento { IdDe = idDe, IdPara = idPara });
                    }
                }
            }
            return mapeamentos;
        }

        #endregion


    } // Fim da classe frmDePara

    #region DTOS

    // MODELOS DOS DTOS
    public class MigracaoParaGridDTO
    {
        public int IdConfig { get; set; }
        public string SistemaOrigem { get; set; }
        public DateTime? DataTermino { get; set; }
    }

    public class ItemEvoDTO
    {
        public int Id { get; set; }
        public string Descricao { get; set; }
        public int? Vigencia { get; set; }

    }

    public class ItemMigradoDTO
    {
        public int Id { get; set; }
        public string Descricao { get; set; }
        public int? Vigencia { get; set; }
        public string IdContratoEvo { get; set; }
    }

    public class DeParaMapeamento
    {
        public int IdDe { get; set; }
        public int IdPara { get; set; }
    }

    #endregion
}
