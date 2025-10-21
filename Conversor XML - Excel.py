from tkinter import *
from tkinter import messagebox, filedialog
import xml.etree.ElementTree as ET
import pandas as pd
import os
import base64

# ---------- ÍCONE ----------
icon_base64 = """
iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAABhUlEQVQ4T52SMU4CURSGn3Nn
...
"""
icondata = base64.b64decode(icon_base64)
with open("icon.ico", "wb") as iconfile:
    iconfile.write(icondata)

# ---------- JANELA TKINTER ----------
tkWindow = Tk()
tkWindow.configure(background="lightgray")
tkWindow.geometry('400x150')
tkWindow.title('Conversor XML para Excel')
tkWindow.eval('tk::PlaceWindow . center')
# tkWindow.wm_iconbitmap("icon.ico")

# ---------- FUNÇÃO PRINCIPAL ----------
def xmlnfe():
    messagebox.showinfo('Processo', 'Selecione a pasta com os XML')
    path = filedialog.askdirectory()
    if not path:
        return

    messagebox.showinfo('Processo', 'Selecione onde deseja salvar o Relatório em Excel.')
    savefile = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                            filetypes=[("Excel files", "*.xlsx")])
    if not savefile:
        return

    df = pd.DataFrame()  # DataFrame vazio

    for filename in os.listdir(path):
        if not filename.endswith('.xml'):
            continue
        fullname = os.path.join(path, filename)

        try:
            parser = ET.XMLParser(encoding='utf-8')
            tree = ET.parse(fullname, parser=parser)
            doc = tree.getroot()

            # ------- INFORMAÇÕES DA NFE -------
            ns = {'nfe': 'http://www.portalfiscal.inf.br/nfe'}

            numeronfe = doc.find('.//nfe:nNF', ns).text if doc.find('.//nfe:nNF', ns) is not None else ""
            data = doc.find('.//nfe:dhEmi', ns).text if doc.find('.//nfe:dhEmi', ns) is not None else ""
            cnpjemit = doc.find('.//nfe:emit/nfe:CNPJ', ns).text if doc.find('.//nfe:emit/nfe:CNPJ', ns) is not None else ""
            chNFe = doc.find('.//nfe:infProt/nfe:chNFe', ns).text if doc.find('.//nfe:infProt/nfe:chNFe', ns) is not None else ""
            vpisret = doc.find('.//nfe:vRetPIS', ns).text if doc.find('.//nfe:vRetPIS', ns) is not None else 0
            vcofinsret = doc.find('.//nfe:vRetCOFINS', ns).text if doc.find('.//nfe:vRetCOFINS', ns) is not None else 0
            vnf = doc.find('.//nfe:vNF', ns).text if doc.find('.//nfe:vNF', ns) is not None else 0

            # ------- DETALHES DOS PRODUTOS -------
            for det in doc.findall('.//nfe:det', ns):
                produto = det.find('nfe:prod', ns)
                imposto = det.find('nfe:imposto', ns)

                codprod = produto.find('nfe:cProd', ns).text if produto.find('nfe:cProd', ns) is not None else ""
                xprod = produto.find('nfe:xProd', ns).text if produto.find('nfe:xProd', ns) is not None else ""
                ncm = produto.find('nfe:NCM', ns).text if produto.find('nfe:NCM', ns) is not None else ""
                cfop = produto.find('nfe:CFOP', ns).text if produto.find('nfe:CFOP', ns) is not None else ""
                vprod = float(produto.find('nfe:vProd', ns).text) if produto.find('nfe:vProd', ns) is not None else 0
                vfrete = float(produto.find('nfe:vFrete', ns).text) if produto.find('nfe:vFrete', ns) is not None else 0
                vdesc = float(produto.find('nfe:vDesc', ns).text) if produto.find('nfe:vDesc', ns) is not None else 0
                voutro = float(produto.find('nfe:vOutro', ns).text) if produto.find('nfe:vOutro', ns) is not None else 0
                vsegu = float(produto.find('nfe:vSeg', ns).text) if produto.find('nfe:vSeg', ns) is not None else 0
                vICMSDeson = float(imposto.find('.//nfe:vICMSDeson', ns).text) if imposto is not None and imposto.find('.//nfe:vICMSDeson', ns) is not None else 0

                # ------- ICMS -------
                icms = imposto.find('nfe:ICMS', ns)
                if icms is not None:
                    csticms = icms.find('nfe:CST', ns).text if icms.find('nfe:CST', ns) is not None else ""
                    vbcicms = float(icms.find('nfe:vBC', ns).text) if icms.find('nfe:vBC', ns) is not None else 0
                    picms = float(icms.find('nfe:pICMS', ns).text) if icms.find('nfe:pICMS', ns) is not None else 0
                    vicms = float(icms.find('nfe:vICMS', ns).text) if icms.find('nfe:vICMS', ns) is not None else 0
                else:
                    csticms, vbcicms, picms, vicms = "", 0, 0, 0

                # ------- IPI -------
                ipi = imposto.find('nfe:IPI', ns)
                if ipi is not None:
                    cstipi = ipi.find('nfe:CST', ns).text if ipi.find('nfe:CST', ns) is not None else ""
                    vbcipi = float(ipi.find('nfe:vBC', ns).text) if ipi.find('nfe:vBC', ns) is not None else 0
                    pipi = float(ipi.find('nfe:pIPI', ns).text) if ipi.find('nfe:pIPI', ns) is not None else 0
                    vipi = float(ipi.find('nfe:vIPI', ns).text) if ipi.find('nfe:vIPI', ns) is not None else 0
                else:
                    cstipi, vbcipi, pipi, vipi = "", 0, 0, 0

                # ------- PIS -------
                pis = imposto.find('nfe:PIS', ns)
                if pis is not None:
                    cstpis = pis.find('nfe:CST', ns).text if pis.find('nfe:CST', ns) is not None else ""
                    vbcpis = float(pis.find('nfe:vBC', ns).text) if pis.find('nfe:vBC', ns) is not None else 0
                    ppis = float(pis.find('nfe:pPIS', ns).text) if pis.find('nfe:pPIS', ns) is not None else 0
                    vpis = float(pis.find('nfe:vPIS', ns).text) if pis.find('nfe:vPIS', ns) is not None else 0
                else:
                    cstpis, vbcpis, ppis, vpis = "", 0, 0, 0

                # ------- COFINS -------
                cofins = imposto.find('nfe:COFINS', ns)
                if cofins is not None:
                    cstcofins = cofins.find('nfe:CST', ns).text if cofins.find('nfe:CST', ns) is not None else ""
                    vbccofins = float(cofins.find('nfe:vBC', ns).text) if cofins.find('nfe:vBC', ns) is not None else 0
                    pcofins = float(cofins.find('nfe:pCOFINS', ns).text) if cofins.find('nfe:pCOFINS', ns) is not None else 0
                    vcofins = float(cofins.find('nfe:vCOFINS', ns).text) if cofins.find('nfe:vCOFINS', ns) is not None else 0
                else:
                    cstcofins, vbccofins, pcofins, vcofins = "", 0, 0, 0

                # ------- ADICIONA AO DATAFRAME -------
                df = pd.concat([df, pd.DataFrame([{
                    'NF': numeronfe,
                    'CNPJ': cnpjemit,
                    'DATA': data,
                    'CHNFE': chNFe,
                    'VALOR NFE': vnf,
                    'CODPROD': codprod,
                    'XPROD': xprod,
                    'NCM': ncm,
                    'CFOP': cfop,
                    'VPROD': vprod,
                    'VFRETE': vfrete,
                    'VDESC': vdesc,
                    'VOUTRO': voutro,
                    'VSEGU': vsegu,
                    'VICMS_DESON': vICMSDeson,
                    'CST_ICMS': csticms,
                    'VBC_ICMS': vbcicms,
                    'PICMS': picms,
                    'VICMS': vicms,
                    'CST_IPI': cstipi,
                    'VBC_IPI': vbcipi,
                    'PIPI': pipi,
                    'VIPI': vipi,
                    'CST_PIS': cstpis,
                    'VBC_PIS': vbcpis,
                    'PPIS': ppis,
                    'VPIS': vpis,
                    'VRET_PIS': vpisret,
                    'CST_COFINS': cstcofins,
                    'VBC_COFINS': vbccofins,
                    'PCOFINS': pcofins,
                    'VCOFINS': vcofins,
                    'VRET_COFINS': vcofinsret
                }])], ignore_index=True)

        except Exception as e:
            print(f"Erro ao processar {filename}: {e}")
            continue

    # ---------- SALVA EXCEL ----------
    if not df.empty:
        df.to_excel(savefile, index=False)
        messagebox.showinfo('Concluído', 'Conversão concluída com sucesso!')
    else:
        messagebox.showwarning('Aviso', 'Nenhum XML válido foi processado.')

# ---------- BOTÃO ----------
botao = Button(tkWindow, text="Converter XML para Excel", command=xmlnfe, bg="lightblue", font=("Arial", 12))
botao.pack(pady=40)

tkWindow.mainloop()
