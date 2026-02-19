import { useState, useEffect } from 'react';
import * as XLSX from 'xlsx'; // Biblioteca para manipular arquivos Excel
import '../csscomponents/importar.css';
import { Html5QrcodeScanner, Html5QrcodeSupportedFormats } from 'html5-qrcode'; // Biblioteca do Scanner

function Importar() {
  // --- ESTADOS DA APLICAÇÃO ---
  const [novoProduto, setNovoProduto] = useState(null);       // Controla o card de cadastro de novos itens
  const [produtoEscaneado, setProdutoEscaneado] = useState(null); // Controla o card de ajuste de estoque
  const [arquivoSelecionado, setArquivoSelecionado] = useState(null); // Armazena o arquivo Excel carregado
  const [mensagem, setMensagem] = useState("");              // Mensagens de feedback (sucesso/erro)
  const [historicoImport, setHistoricoImport] = useState([]); // Armazena os últimos 5 uploads realizados
  const [scannerAtivo, setScannerAtivo] = useState(false);    // Controla se a câmera está ligada ou desligada

  // Carrega o histórico de importação do navegador ao abrir a página
  useEffect(() => {
    const salvo = localStorage.getItem("historico_importacao");
    if (salvo) setHistoricoImport(JSON.parse(salvo));
  }, []);

  // --- FUNÇÃO: ATUALIZA QUANTIDADE NO LOCALSTORAGE ---
  const salvarNovaQtd = (novoValor) => {
    const valorNum = parseInt(novoValor);
    if (isNaN(valorNum)) return; // Evita salvar se o campo estiver vazio ou inválido

    // Atualiza o estado visual para o usuário ver o número mudar
    setProdutoEscaneado(prev => ({ ...prev, quantidade: valorNum }));

    // Atualiza o banco de dados local (LocalStorage)
    const inventarioAtual = JSON.parse(localStorage.getItem("meu_inventario") || "[]");
    const inventarioAtualizado = inventarioAtual.map(item => 
      String(item.codigo).trim() === String(produtoEscaneado.codigo).trim() 
      ? { ...item, quantidade: valorNum } 
      : item
    );
    
    localStorage.setItem("meu_inventario", JSON.stringify(inventarioAtualizado));
  };

  // --- FUNÇÃO: CADASTRAR NOVO PRODUTO COM ID SEQUENCIAL ---
  const finalizarCadastroNovo = () => {
    if (!novoProduto.nome) {
      alert("Por favor, digite o nome do produto.");
      return;
    }

    const inventarioAtual = JSON.parse(localStorage.getItem("meu_inventario") || "[]");

    // Lógica para manter o ID crescente (1, 2, 3...) em vez de números aleatórios
    const idsExistentes = inventarioAtual.map(item => Number(item.id) || 0);
    const maiorId = idsExistentes.length > 0 ? Math.max(...idsExistentes) : 0;
    const proximoId = maiorId + 1;

    const itemParaSalvar = {
      id: proximoId,
      codigo: novoProduto.codigo,
      nome: novoProduto.nome,
      quantidade: novoProduto.quantidade
    };

    const novoInventario = [...inventarioAtual, itemParaSalvar];
    localStorage.setItem("meu_inventario", JSON.stringify(novoInventario));
    
    setProdutoEscaneado(itemParaSalvar); // Abre o card de ajuste para o novo item
    setNovoProduto(null);                // Fecha o card de cadastro
    setMensagem(`Produto #${proximoId} cadastrado com sucesso!`);
  };

  // --- CONFIGURAÇÃO E CICLO DE VIDA DO SCANNER ---
  useEffect(() => {
    let scanner = null;
    if (scannerAtivo) {
      const timeoutId = setTimeout(() => {
        try {
          scanner = new Html5QrcodeScanner("leitor-camera", {
            fps: 20, 
            qrbox: { width: 320, height: 150 },
            aspectRatio: 1.0,
            experimentalFeatures: { useBarCodeDetectorIfSupported: true },
            videoConstraints: { facingMode: "environment" }, // Prioriza câmera traseira
            formatsToSupport: [ 
              Html5QrcodeSupportedFormats.EAN_13, 
              Html5QrcodeSupportedFormats.EAN_8, 
              Html5QrcodeSupportedFormats.CODE_128 
            ]
          });

          scanner.render((codigoLido) => {
            const dadosSalvos = JSON.parse(localStorage.getItem("meu_inventario") || "[]");
            const produto = dadosSalvos.find(item => String(item.codigo).trim() === String(codigoLido).trim());

            if (produto) {
              setProdutoEscaneado(produto); // Se achou, abre o card de ajuste
              setScannerAtivo(false);
              scanner.clear();
            } else {
              // Se não achou, abre o card de cadastro com o código já preenchido
              setNovoProduto({
                codigo: codigoLido,
                nome: "",
                quantidade: 1
              });
              setScannerAtivo(false);
              scanner.clear();
            }
          }, (erro) => { /* Ignora erros de foco da câmera */ });
        } catch (err) {
          console.error("Erro ao iniciar scanner:", err);
        }
      }, 400);

      return () => {
        clearTimeout(timeoutId);
        if (scanner) scanner.clear().catch(err => console.error("Erro ao limpar scanner", err));
      };
    }
  }, [scannerAtivo]);

  // --- LÓGICA DE IMPORTAÇÃO DE ARQUIVO EXCEL ---
  const alternarScanner = () => {
    setProdutoEscaneado(null);
    setNovoProduto(null);
    setScannerAtivo(!scannerAtivo);
  };

  const selecionarArquivo = (e) => {
    if (e.target.files.length > 0) {
      setArquivoSelecionado(e.target.files[0]);
      setMensagem(""); 
    }
  };

  const processarEnvio = () => {
    if (!arquivoSelecionado) return;
    const leitor = new FileReader();
    leitor.onload = (evento) => {
      try {
        const dadosBinarios = evento.target.result;
        const livro = XLSX.read(dadosBinarios, { type: 'binary' });
        const planilha = livro.Sheets[livro.SheetNames[0]];
        const dadosJson = XLSX.utils.sheet_to_json(planilha);

        // Mapeia e padroniza as colunas do Excel
        const novosItens = dadosJson.map((linha, index) => {
          const linhaLimpa = {};
          Object.keys(linha).forEach(chave => {
            linhaLimpa[chave.trim().toUpperCase()] = linha[chave];
          });
          return {
            id: Number(linhaLimpa.ID) || (Date.now() + index),
            codigo: String(linhaLimpa.CODIGO || linhaLimpa.COD || linhaLimpa.REF || "S/C").trim(),
            nome: String(linhaLimpa.NOME || linhaLimpa.DESCRICAO || linhaLimpa.DESCRIÇÃO || linhaLimpa.PRODUTO || "Item sem Nome"),
            quantidade: Number(linhaLimpa.QTD || linhaLimpa.QUANTIDADE || linhaLimpa.ESTOQUE) || 0
          };
        });

        const listaAntiga = JSON.parse(localStorage.getItem("meu_inventario") || "[]");
        localStorage.setItem("meu_inventario", JSON.stringify([...listaAntiga, ...novosItens]));
        
        // Atualiza o histórico de uploads
        const novaImportacao = {
          id: Date.now(),
          nomeArquivo: arquivoSelecionado.name,
          data: new Date().toLocaleString(),
          qtdItens: novosItens.length
        };
        const novoHistorico = [novaImportacao, ...historicoImport].slice(0, 5);
        setHistoricoImport(novoHistorico);
        localStorage.setItem("historico_importacao", JSON.stringify(novoHistorico));
        setMensagem(`Sucesso! ${novosItens.length} itens importados.`);
        setArquivoSelecionado(null);
      } catch (err) {
        setMensagem("Erro ao ler o arquivo.");
      }
    };
    leitor.readAsBinaryString(arquivoSelecionado);
  };

  return (
    <div className="importar-container">
      <h1 className="titulo-sessao">Importação de Dados</h1>
      
      <div style={{ maxWidth: '600px', margin: '0 auto 20px auto', textAlign: 'center' }}>
        <button onClick={alternarScanner} className="btn-scanner-toggle">
          {scannerAtivo ? "❌ Fechar Câmera" : "📷 Abrir Scanner de Produtos"}
        </button>

        <div style={{ display: scannerAtivo ? 'block' : 'none', marginTop: '15px', background: '#222', padding: '10px', borderRadius: '10px' }}>
          <div id="leitor-camera" style={{ width: '100%', minHeight: '300px' }}></div>
        </div>

        {/* --- INTERFACE: CARD DE AJUSTE (PRODUTO QUE JÁ EXISTE) --- */}
        {produtoEscaneado && (
          <div className="card-ajuste-leitura">
             <button className="btn-fechar-card" onClick={() => setProdutoEscaneado(null)}>×</button>
             <h3>{produtoEscaneado.nome}</h3>
             <span className="codigo-label">{produtoEscaneado.codigo}</span>
             
             <div className="controle-qtd-container">
                <button className="btn-qtd" onClick={() => salvarNovaQtd(produtoEscaneado.quantidade - 1)}>-</button>
                <input 
                  type="number" 
                  inputMode="numeric" 
                  className="input-qtd"
                  value={produtoEscaneado.quantidade}
                  onChange={(e) => salvarNovaQtd(e.target.value)}
                />
                <button className="btn-qtd" onClick={() => salvarNovaQtd(produtoEscaneado.quantidade + 1)}>+</button>
             </div>
             <p className="txt-aviso-salvo">✓ Salvo automaticamente no dispositivo</p>
          </div>
        )}

        {/* --- INTERFACE: CARD DE CADASTRO (PRODUTO NOVO) --- */}
        {novoProduto && (
          <div className="card-ajuste-leitura" style={{ borderColor: '#eab308' }}>
            <button className="btn-fechar-card" onClick={() => setNovoProduto(null)}>×</button>
            <h3 style={{ color: '#eab308' }}>⚠️ Novo Produto</h3>
            <p style={{ fontSize: '12px', marginBottom: '15px' }}>Código Escaneado: {novoProduto.codigo}</p>

            <div style={{ textAlign: 'left', marginBottom: '15px' }}>
              <input 
                type="text" 
                className="input-qtd" 
                style={{ width: '100%', fontSize: '18px', marginBottom: '10px', textAlign: 'left', padding: '15px' }} 
                placeholder="Nome do Produto..." 
                value={novoProduto.nome}
                onChange={(e) => setNovoProduto({...novoProduto, nome: e.target.value})}
              />
              
              <div className="controle-qtd-container">
                 <button className="btn-qtd" onClick={() => setNovoProduto({...novoProduto, quantidade: novoProduto.quantidade - 1})}>-</button>
                 <input 
                    type="number" 
                    inputMode="numeric" 
                    className="input-qtd"
                    value={novoProduto.quantidade}
                    onChange={(e) => setNovoProduto({...novoProduto, quantidade: parseInt(e.target.value) || 0})}
                 />
                 <button className="btn-qtd" onClick={() => setNovoProduto({...novoProduto, quantidade: novoProduto.quantidade + 1})}>+</button>
              </div>
            </div>

            <button onClick={finalizarCadastroNovo} className="btn-scanner-toggle" style={{ background: '#eab308', width: '100%', marginTop: '10px' }}>
              Confirmar Cadastro
            </button>
          </div>
        )}
      </div>

      {/* --- LAYOUT DE IMPORTAÇÃO MANUAL (EXCEL) --- */}
      <div className="importar-flex-layout">
        <div className="importar-sidebar">
          <div className="grupo-upload">
            <p className="legenda-grande">Atualize seu estoque via Excel</p>
            <input type="file" id="arquivo-input" accept=".xlsx, .xls" onChange={selecionarArquivo} style={{ display: 'none' }} />
            <label htmlFor="arquivo-input" className={`area-upload-lateral ${arquivoSelecionado ? 'ativo' : ''}`}>
              <span className="icon-upload">📁</span>
              <span className="text-upload">{arquivoSelecionado ? "Alterar Arquivo" : "Selecionar arquivo xls"}</span>
            </label>
          </div>
        </div>

        <div className="card-importar-compacto">
          <div className="secao-confirmacao">
            <h3>Ações</h3>
            <button onClick={processarEnvio} disabled={!arquivoSelecionado} className="btn-confirmar-import">
              Confirmar e Enviar
            </button>
            {mensagem && <p className={mensagem.includes("Erro") ? "msg-erro-small" : "msg-sucesso-small"}>{mensagem}</p>}
          </div>
          <div className="linha-divisor"></div>
          <div className="secao-historico">
            <h3>Últimos Uploads</h3>
            <ul className="lista-historico">
              {historicoImport.map(item => (
                <li key={item.id}>
                  <div className="hist-info">
                    <strong>{item.nomeArquivo}</strong>
                    <span>{item.data}</span>
                  </div>
                  <span className="hist-qtd">+{item.qtdItens}</span>
                </li>
              ))}
            </ul>
          </div>
        </div>
      </div>
    </div>
  );
}

export default Importar;