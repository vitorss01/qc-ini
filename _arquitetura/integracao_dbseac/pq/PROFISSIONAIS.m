// =====================================================================
//  PROFISSIONAIS -- ADR-113: profissionais registrados (login e assinatura)
//  Le a tabela tb_registro_usuários do QC_INI_cadastrar usuários.xlsm
//  (cadastro central). O VBA (mUsuariosCentral.AtualizarProfissionais) copia
//  o arquivo para uma pasta temporaria e grava o caminho da copia em
//  CFG USUARIOS_LEITURA antes de atualizar -- o administrador pode estar com
//  o arquivo aberto. As colunas sao lidas POR POSICAO (A..G), conferido o cabecalho,
//  e ganham nomes fixos. A coluna ASSINATURA (imagem dentro da celula) nao passa pelo Power
//  Query: sai vazia aqui e o VBA cola a imagem de cada linha depois.
// =====================================================================
let
    C = CFG_INTEGRACAO,
    Cam = Record.FieldOrDefault(C, "USUARIOS_LEITURA", null),
    Fonte = Excel.Workbook(File.Contents(Cam), null, true),
    T = Fonte{[Item = "tb_registro_usuários", Kind = "Table"]}[Data],
    Orig = List.FirstN(Table.ColumnNames(T), 7),
    // ADR-113 (revisao): a posicao so vale com o cabecalho esperado -- uma coluna inserida no central deslocaria
    // SITUACAO e devolveria o acesso a um INATIVO. Cabecalho fora do esperado = erro (a tabela anterior fica).
    Esperado = {"func", "login", "cargo", "senha", "assin", "conselho", "situa"},
    Confere = List.Count(Orig) = 7 and List.AllTrue(List.Transform({0..6}, (i) => Text.Contains(Text.Lower(Orig{i}), Esperado{i}))),
    Checado = if Confere then T else error Error.Record("QC_INI", "tb_registro_usuários fora do layout esperado (A..G): " & Text.Combine(Orig, " | ")),
    Nomes = {"FUNCIONÁRIO", "LOGIN", "CARGO", "SENHA_HASH", "ASSINATURA", "CONSELHO", "SITUAÇÃO"},
    Sel = Table.SelectColumns(Checado, Orig),
    Ren = Table.RenameColumns(Sel, List.Zip({Orig, Nomes})),
    SemImagem = Table.AddColumn(Table.RemoveColumns(Ren, {"ASSINATURA"}), "ASSINATURA", each null, type any),
    Textos = Table.TransformColumns(SemImagem,
        List.Transform({"FUNCIONÁRIO", "LOGIN", "CARGO", "SENHA_HASH", "CONSELHO", "SITUAÇÃO"},
            (c) => {c, each try (if _ = null then null else Text.Trim(Text.From(_))) otherwise null, type nullable text})),
    ComLogin = Table.SelectRows(Textos, each [LOGIN] <> null and [LOGIN] <> ""),
    Saida = Table.ReorderColumns(ComLogin, Nomes)
in
    Saida
