<?php

namespace App\Console\Commands;

use Illuminate\Console\Attributes\Description;
use Illuminate\Console\Attributes\Signature;
use Illuminate\Console\Command;
use Illuminate\Support\Facades\File;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Color;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

#[Signature('detalhamento:montar-sumario {arquivo : Caminho do Detalhamento.xlsx (com a coluna Cliente já preenchida pelo detalhamento:preencher-cliente)} {--saida= : Caminho do .xlsx final (padrão: storage/app/private/planilhas/Detalhamento_Final/detalhamento_final.xlsx)}')]
#[Description('Último passo: reduz a aba de detalhamento às colunas Região, Data, Hora, Destino, Duração, Valor e Cliente, renomeia para Bilhetagem e cria a aba Sumário (primeira aba) com cada cliente uma única vez e o total via SOMASE. Grava o resultado em Detalhamento_Final/detalhamento_final.xlsx, sem alterar o arquivo de entrada.')]
class DetalhamentoMontarSumario extends Command
{
    /**
     * Coluna final da aba Bilhetagem => coluna de origem na aba de detalhamento.
     * A ordem importa: Valor fica em F e Cliente em G, que é o que a fórmula do Sumário usa.
     */
    private const array COLUNAS_BILHETAGEM = [
        'Região' => 'Regiao',
        'Data' => 'Data',
        'Hora' => 'hora',
        'Destino' => 'Destino Formatado',
        'Duração' => 'Duracao',
        'Valor' => 'Preco',
        'Cliente' => 'Cliente',
    ];

    /**
     * "Azul-escuro" da paleta padrão do Excel, usado no fundo do cabeçalho do Sumário.
     */
    private const string AZUL_ESCURO = 'FF002060';

    public function handle(): int
    {
        $arquivo = $this->argument('arquivo');

        if (! is_file($arquivo)) {
            $this->error("Arquivo não encontrado: {$arquivo}");

            return self::FAILURE;
        }

        $spreadsheet = IOFactory::load($arquivo);
        $abaDetalhamento = $this->encontrarAbaDetalhamento($spreadsheet);

        if ($abaDetalhamento === null) {
            $this->error('Não foi encontrada a aba de detalhamento (CDR) no arquivo.');

            return self::FAILURE;
        }

        $linhasBilhetagem = $this->montarLinhasBilhetagem($abaDetalhamento);

        if ($linhasBilhetagem === null) {
            $colunas = implode('", "', self::COLUNAS_BILHETAGEM);
            $this->error("A aba de detalhamento precisa das colunas \"{$colunas}\".");

            return self::FAILURE;
        }

        $clientes = $this->listarClientes($linhasBilhetagem);

        $this->substituirAba($spreadsheet, $abaDetalhamento, 'Bilhetagem', $linhasBilhetagem);
        $this->criarAbaSumario($spreadsheet, $clientes);

        $saida = $this->option('saida')
            ?? storage_path('app/private/planilhas/Detalhamento_Final/detalhamento_final.xlsx');

        File::ensureDirectoryExists(dirname($saida));
        (new Xlsx($spreadsheet))->save($saida);

        $semCliente = collect($linhasBilhetagem)->skip(1)->filter(fn (array $linha) => blank($linha[6]))->count();

        $this->info("Arquivo final gerado em: {$saida}");
        $this->line('Linhas na aba Bilhetagem: '.(count($linhasBilhetagem) - 1));
        $this->line('Clientes no Sumário: '.count($clientes));

        if ($semCliente > 0) {
            $this->warn("Ligações sem cliente (fora do Sumário): {$semCliente}");
        }

        return self::SUCCESS;
    }

    private function encontrarAbaDetalhamento(Spreadsheet $spreadsheet): ?Worksheet
    {
        foreach ($spreadsheet->getAllSheets() as $sheet) {
            if (! \in_array($sheet->getTitle(), ['Tarifador', 'Sumário'], true)) {
                return $sheet;
            }
        }

        return null;
    }

    /**
     * Mantém só as colunas de COLUNAS_BILHETAGEM, na ordem definida, com os cabeçalhos finais.
     *
     * @return array<int, array<int, string|float|null>>|null
     */
    private function montarLinhasBilhetagem(Worksheet $aba): ?array
    {
        $linhas = $aba->toArray(null, true, false, false);
        $cabecalho = $linhas[0] ?? [];

        $indices = array_map(
            fn (string $colunaOrigem) => array_search($colunaOrigem, $cabecalho, true),
            array_values(self::COLUNAS_BILHETAGEM),
        );

        if (\in_array(false, $indices, true)) {
            return null;
        }

        $indiceValor = $indices[5];
        $resultado = [array_keys(self::COLUNAS_BILHETAGEM)];

        foreach (array_slice($linhas, 1) as $linha) {
            if (blank($linha[$indices[1]] ?? null)) {
                continue;
            }

            $novaLinha = array_map(fn (int $indice) => $linha[$indice] ?? null, $indices);
            $novaLinha[5] = (float) ($linha[$indiceValor] ?? 0);

            $resultado[] = $novaLinha;
        }

        return $resultado;
    }

    /**
     * Clientes distintos (sem repetição), em ordem alfabética, ignorando as ligações sem cliente.
     *
     * @param  array<int, array<int, string|float|null>>  $linhasBilhetagem
     * @return array<int, string>
     */
    private function listarClientes(array $linhasBilhetagem): array
    {
        return collect($linhasBilhetagem)
            ->skip(1)
            ->map(fn (array $linha) => trim((string) $linha[6]))
            ->filter()
            ->unique()
            ->sort(fn (string $a, string $b) => strnatcasecmp($a, $b))
            ->values()
            ->all();
    }

    /**
     * @param  array<int, array<int, string|float|null>>  $linhas
     */
    private function substituirAba(Spreadsheet $spreadsheet, Worksheet $aba, string $titulo, array $linhas): void
    {
        $spreadsheet->removeSheetByIndex($spreadsheet->getIndex($aba));

        $novaAba = $spreadsheet->createSheet(0);
        $novaAba->setTitle($titulo);
        $novaAba->fromArray($linhas, null, 'A1', true);
        $this->ajustarLayout($novaAba);
    }

    /**
     * Cria a aba Sumário como primeira aba. O total de cada cliente usa a fórmula
     * =SOMASE(Bilhetagem!G:G;A2;Bilhetagem!F:F) (Cliente em G, Valor em F).
     *
     * @param  array<int, string>  $clientes
     */
    private function criarAbaSumario(Spreadsheet $spreadsheet, array $clientes): void
    {
        if ($spreadsheet->sheetNameExists('Sumário')) {
            $spreadsheet->removeSheetByIndex($spreadsheet->getIndex($spreadsheet->getSheetByName('Sumário')));
        }

        $aba = $spreadsheet->createSheet(0);
        $aba->setTitle('Sumário');
        $aba->fromArray(['CLIENTE', 'TOTAL'], null, 'A1');

        foreach ($clientes as $i => $cliente) {
            $linha = $i + 2;
            $aba->setCellValueExplicit("A{$linha}", $cliente, DataType::TYPE_STRING);
            $aba->setCellValue("B{$linha}", "=SUMIF(Bilhetagem!G:G,A{$linha},Bilhetagem!F:F)");
        }

        $this->ajustarLayout($aba);
        $this->estilizarSumario($aba);
        $spreadsheet->setActiveSheetIndex(0);
    }

    /**
     * Cabeçalho com letra branca sobre fundo azul-escuro e todas as bordas
     * do cabeçalho até o último total.
     */
    private function estilizarSumario(Worksheet $aba): void
    {
        $aba->getStyle('A1:B1')->applyFromArray([
            'font' => ['color' => ['argb' => Color::COLOR_WHITE]],
            'fill' => [
                'fillType' => Fill::FILL_SOLID,
                'startColor' => ['argb' => self::AZUL_ESCURO],
            ],
        ]);

        $aba->getStyle("A1:B{$aba->getHighestRow()}")->getBorders()->getAllBorders()->setBorderStyle(Border::BORDER_THIN);
    }

    private function ajustarLayout(Worksheet $aba): void
    {
        foreach (range('A', $aba->getHighestColumn()) as $coluna) {
            $aba->getColumnDimension($coluna)->setAutoSize(true);
        }

        $aba->setAutoFilter("A1:{$aba->getHighestColumn()}{$aba->getHighestRow()}");
    }
}
