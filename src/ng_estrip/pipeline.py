"""The photo workflow: match, crop, index and build every gallery."""
from __future__ import annotations

import re
from collections import defaultdict

from ng_estrip.core.audit import (
    csv_write,
)
from ng_estrip.core.constants import (
    AD_CAT,
    AD_MIC,
    DD_CAT,
    EST_CAT,
    EST_MCF,
    FOLDER_MIC_PLATE_INFO,
    ROUNDED,
    VALID_EXTENSIONS,
    WGS_CAT,
)
from ng_estrip.core.ids import (
    canonical,
    safe_name,
)
from ng_estrip.core.records import (
    BREAKPOINTS_DISPLAY,
    ComparisonRow,
    category,
)
from ng_estrip.galleries.docx_gallery import (
    build_docx_gallery,
)
from ng_estrip.galleries.pdf_gallery import (
    build_native_pdf_gallery,
)
from ng_estrip.galleries.pptx_common import (
    _cleanup_pptx_temp_files,
)
from ng_estrip.galleries.pptx_decks import (
    build_circular_transparent_only_pptx,
    build_dual_only_pptx,
    build_master_pptx,
    build_per_isolate_pptx,
    build_raw_only_pptx,
)
from ng_estrip.galleries.pptx_infographic import (
    build_ng_mic_info_labeled,
)
from ng_estrip.galleries.pptx_summary import (
    build_thesis_summary_pptx,
)
from ng_estrip.imaging.crop import (
    est_crop,
)
from ng_estrip.imaging.info_image import (
    compose_ng_mic_plate_info_image,
)
from ng_estrip.io.photo_index import (
    extract_date_key_from_path,
    extract_label_parts,
    parse_isolate_folder_name,
)


def est_gallery(raw,root,book,audit):
    def fmt(value):return "" if value is None else str(value)
    BREAKPOINTS_DISPLAY[:] = book.breakpoints
    target=root/"EST_Photos"
    target.mkdir(exist_ok=True)
    groups=defaultdict(list)
    for path in sorted(raw.rglob("*")):
        if not path.is_file() or path.suffix.lower() not in VALID_EXTENSIONS or "_NEEDS_REVIEW" in path.parts:continue
        name,drug=extract_label_parts(path)
        dirs=path.relative_to(raw).parts[:-1]
        named=[p for p in dirs if re.match(r"(?i)^isolate[ _-]*id",p)]
        from_dir=parse_isolate_folder_name(named[-1]) if named else None
        key=canonical(from_dir or name)
        file_key=canonical(name)
        if from_dir and file_key in book.ids and file_key!=key:
            audit.add("E-strip photos","collision",f"folder / filename disagreement: {path}");continue
        if not drug or not re.fullmatch(r"[\w. -]+",key):
            audit.add("E-strip photos","review",f"unresolved photo identity: {path}");continue
        groups[key,drug].append((path,from_dir or name))
    comparison=defaultdict(list);lookup={};mcf={}
    for (key,drug),row in book.values.items():
        val,cat,mc=(fmt(row.get(f)) for f in (ROUNDED,EST_CAT,EST_MCF))
        lookup[key,drug]=(val,cat)
        mcf[key,drug]=mc
        meta=book.metadata.get(key,{})
        cr=ComparisonRow(isolate=key,mcfarland=mc,est_mic=val,est_cat=cat,
                         ad_mic=fmt(row.get(AD_MIC)),ad_cat=fmt(row.get(AD_CAT)),dd_cat=fmt(row.get(DD_CAT)),
                         wgs_cat=fmt(row.get(WGS_CAT)),population=fmt(meta.get("population")),
                         study_time=fmt(meta.get("study time")),place=fmt(meta.get("place")),specimen_type=fmt(meta.get("specimen type")))
        for pair in ("est_vs_dd","est_vs_ad","ad_vs_dd","est_vs_wgs","dd_vs_wgs","ad_vs_wgs"):
            a,b=pair.split("_vs_")
            c1,c2=category(getattr(cr,a+"_cat")),category(getattr(cr,b+"_cat"))
            if c1 and c2:setattr(cr,pair,"Match" if c1==c2 else "Not_Match")
        comparison[drug].append(cr)
    records=[];index=[]
    for (key,drug),sources in groups.items():
        if len({str(n).upper() for _,n in sources})>1:
            audit.add("E-strip photos","collision",f"{key} {drug}: {sources}");continue
        sources.sort(key=lambda item:(extract_date_key_from_path(item[0]),str(item[0])),reverse=True)
        path=sources[0][0]
        for old,_ in sources[1:]:index.append([old,key,drug,"earlier capture",None,None])
        row=book.values.get((key,drug),{})
        out=target/("IsolateID_"+safe_name(key))
        if key not in book.ids:audit.add("E-strip photos","review",f"{path}: no matching workbook ID")
        try:
            generated,engine=est_crop(path,out,key,drug,row.get(ROUNDED))
            for rec in generated:
                rec.category=fmt(row.get(EST_CAT)) or "Unknown"
                rec.mic_value=fmt(row.get(ROUNDED)) or None
                rec.mcfarland=fmt(row.get(EST_MCF)) or None
                index.append([path,key,drug,engine,row.get(ROUNDED),rec.image_path.relative_to(root)])
            records.extend(generated)
            info=out/FOLDER_MIC_PLATE_INFO
            info.mkdir(exist_ok=True)
            compose_ng_mic_plate_info_image(generated[-1].image_path,key,drug,fmt(row.get(EST_MCF)),fmt(row.get(ROUNDED)),fmt(row.get(EST_CAT))).save(info/(safe_name(path.stem)+"_Info.png"))
        except Exception as exc:audit.add("E-strip image","failed",f"{path}: {exc}")
    csv_write(target/"image_index.csv",["Source","Canonical ID","Antibiotic","Selection / alignment","Workbook rounded E-strip MIC (µg/mL)","Generated image"],index)
    if not records:
        audit.add("E-strip photos","skipped","no processed E-strip photos");return
    for title,func in (("EST_Master",build_master_pptx),("EST_Per_Isolate",build_per_isolate_pptx),
                       ("EST_Raw",build_raw_only_pptx),("EST_Dual",build_dual_only_pptx),
                       ("EST_Circular",build_circular_transparent_only_pptx),("EST_Thesis_Summary",build_thesis_summary_pptx)):
        func(records,comparison,target/(title+".pptx"))
    build_ng_mic_info_labeled(records,comparison,target)
    build_docx_gallery(records,comparison,lookup,mcf,target/"EST_Gallery.docx")
    build_native_pdf_gallery(records,comparison,target/"EST_Gallery.pdf",lookup=lookup,mcfarland=mcf)
    _cleanup_pptx_temp_files()
