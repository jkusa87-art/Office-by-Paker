import { expect, test } from 'vitest';
import JSZip from 'jszip';
import { blankSlide, newDeck } from '../src/slides/model';
import { importPptx, exportPptx } from '../src/slides/pptx';

const xf = '<a:xfrm flipH="true" flipV="true"><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm>';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
async function slide(body:string) {
  const zip = await JSZip.loadAsync(await exportPptx({...newDeck(),slides:[blankSlide()]}));
  zip.file('ppt/theme/theme1.xml', `<a:theme xmlns:a="${drawing}"><a:themeElements>
    <a:clrScheme><a:accent1><a:srgbClr val="0000ff"/></a:accent1><a:accent2><a:srgbClr val="800000"/></a:accent2></a:clrScheme>
    <a:fontScheme><a:majorFont><a:latin typeface="Major"/></a:majorFont><a:minorFont><a:latin typeface="Minor"/></a:minorFont></a:fontScheme>
    </a:themeElements></a:theme>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="${drawing}" showMasterSp="false">
    <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${body}</p:spTree></p:cSld>
    <p:clrMapOvr><a:overrideClrMapping bg1="accent1" tx1="accent2"/></p:clrMapOvr></p:sld>`);
  return (await importPptx(await zip.generateAsync({type:'uint8array'}))).slides[0];
}

test('PPTX theme references, color transforms and paragraph defaults', async () => {
  const result = await slide(`<p:sp><p:spPr>${xf}<a:prstGeom prst="rect"/></p:spPr>
    <p:style><a:fillRef idx="1"><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:fillRef>
    <a:lnRef idx="2"><a:sysClr val="windowText" lastClr="112233"/></a:lnRef>
    <a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>
    <p:txBody><a:lstStyle><a:defPPr algn="dist"><a:buBlip/><a:defRPr sz="2100" b="1"><a:latin typeface="+mn-lt"/></a:defRPr></a:defPPr></a:lstStyle>
    <a:p><a:r><a:t>A</a:t></a:r><a:r><a:rPr b="0"><a:latin typeface="+mj-lt"/><a:solidFill><a:srgbClr val="000000"><a:lumOff val="20%"/></a:srgbClr></a:solidFill></a:rPr><a:t>B</a:t></a:r></a:p>
    <a:p><a:pPr algn="ctr"><a:buNone/></a:pPr><a:r><a:t>C</a:t></a:r></a:p></p:txBody></p:sp>`);
  expect(result).toMatchObject({bg:'#0000ff',hideMaster:true});
  const el = result.els[0];
  expect(el).toMatchObject({type:'rect',fill:'#000080',line:'#112233'});
  expect(el.paras?.[0]).toMatchObject({bullet:true,align:'justify',runs:[
    {t:'A',font:'Minor',size:21,b:true,color:'#800000'}, {t:'B',font:'Major',size:21,color:'#333333'},
  ]});
  expect(el.paras?.[0].runs[1].b).toBeFalsy();
  expect(el.paras?.[1].bullet).toBeFalsy();
  expect(el.paras?.[1].align).toBe('center');
});

test('PPTX outlined empty boxes, tint, shade and mirrored connectors', async () => {
  const result = await slide(`<p:sp><p:nvSpPr><p:cNvSpPr txBox="true"/></p:nvSpPr>
    <p:spPr>${xf}<a:noFill/><a:ln><a:solidFill><a:srgbClr val="ff0000"><a:tint val="50000"/></a:srgbClr></a:solidFill></a:ln></p:spPr>
    <p:style><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></p:style></p:sp>
    <p:cxnSp><p:spPr>${xf}<a:ln><a:solidFill><a:srgbClr val="ffffff"><a:shade val="20%"/></a:srgbClr></a:solidFill></a:ln></p:spPr></p:cxnSp>`);
  expect([...result.els]).toMatchObject([{type:'text',line:'#ff8080'},{type:'line',fh:true,fv:true,line:'#333333'}]);
  expect(result.els[0].fill).toBeUndefined();
});
