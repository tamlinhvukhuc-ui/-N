import sys,glob,os
d,tmp=sys.argv[1],sys.argv[2]
files=sorted(glob.glob(os.path.join(d,'0*.md')))
texts=[open(f,encoding='utf-8').read().strip() for f in files]
open(os.path.join(d,'production-book-tam-linh-vu-khuc.md'),'w',encoding='utf-8').write('\n\n---\n\n'.join(texts)+'\n')
pb='\n\n```{=openxml}\n<w:p><w:r><w:br w:type="page"/></w:r></w:p>\n```\n\n'
docx_md=pb.join(texts).replace('<br>','⏎')
open(tmp,'w',encoding='utf-8').write(docx_md+'\n')
