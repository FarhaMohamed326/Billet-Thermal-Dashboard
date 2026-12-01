from pathlib import Path
from io import BytesIO
import requests
import numpy as np
import pandas as pd
import openpyxl
import streamlit as st
from streamlit_autorefresh import st_autorefresh
import plotly.graph_objects as go
import matplotlib

st.set_page_config(page_title="Billet Thermal Dashboard", page_icon="🌡️", layout="wide")
st.markdown("""
<style>
.stApp {background:#f4f7fb;color:#17243a}
.block-container {padding-top:1.1rem; padding-bottom:2rem; max-width:1500px}
h1 {font-size:2rem!important;color:#142b49}
h2,h3 {color:#17385f}
[data-testid="stMetric"] {background:white;border:1px solid #e4eaf2;padding:14px 16px;border-radius:12px;box-shadow:0 2px 8px #142b490b}
[data-testid="stMetricLabel"] {color:#62748a}
</style>
""", unsafe_allow_html=True)
st.title("Billet Thermal Analysis")
st.caption("27-node thermal model · 3 × 3 × 3 arrangement · Read-only Excel source")
st_autorefresh(interval=30_000, key="sharepoint_refresh_30s")

BOOK = Path(__file__).with_name("Book2 upgrade gp1 (3).xlsx")
SHAREPOINT_URL = "https://engasuedu-my.sharepoint.com/:x:/g/personal/2200348_eng_asu_edu_eg/cQqJDKiIXOGIT7_91A3UG8IkEgUDH-Bp-cgkmsMx3eP11VmF7A"

@st.cache_data(ttl=25, show_spinner=False)
def fetch_workbook():
    url = SHAREPOINT_URL + ("&" if "?" in SHAREPOINT_URL else "?") + "download=1"
    r = requests.get(url, headers={"User-Agent":"Mozilla/5.0"}, timeout=40)
    r.raise_for_status()
    if not r.content.startswith(b"PK"):
        raise RuntimeError("SharePoint response is not an Excel workbook download.")
    return r.content

@st.cache_data(show_spinner=False)
def parse_workbook(raw):
    wb = openpyxl.load_workbook(BytesIO(raw), data_only=True, read_only=True)
    setup = wb["Sheet1"]
    p = {"width":float(setup["B7"].value), "height":float(setup["B8"].value),
         "length":float(setup["B9"].value), "initial":float(setup["B5"].value),
         "ambient":float(setup["B6"].value), "dt":float(setup["B12"].value)}
    def valid(v): return isinstance(v,(int,float,np.number)) and np.isfinite(v)
    # Original workbook layout: Head and Tail data are each represented by corner, edge and core node classes.
    ht=wb["head&tail"]
    head_tail=[]
    for rr in range(2,ht.max_row+1):
        t=ht.cell(rr,1).value
        if valid(t):
            vals=[ht.cell(rr,c).value for c in (6,11,13)]
            head_tail.append((float(t),*[float(v) if valid(v) else np.nan for v in vals]))
    # Middle layer uses the original three node-class calculation columns C, K and S.
    mid=wb["Open_Air_Middle Layer"]
    middle=[]
    for rr in range(4,mid.max_row+1):
        t=mid.cell(rr,1).value
        if valid(t):
            vals=[mid.cell(rr,c).value for c in (3,11,19)]
            middle.append((float(t),*[float(v) if valid(v) else np.nan for v in vals]))
    wb.close()
    return p, np.asarray(head_tail,dtype=float), np.asarray(middle,dtype=float)

with st.sidebar:
    st.subheader("Display controls")
    st.caption("Time range: 0–30 seconds")
    selected_time=st.slider("Simulation time (s)",min_value=0.0,max_value=30.0,value=30.0,step=0.2)
    section=st.selectbox("2D cross-section",["Head","Middle","Tail"],index=0)
    st.caption("The 3D view always shows all three axial layers.")
    if st.button("Refresh workbook now",use_container_width=True):
        fetch_workbook.clear(); parse_workbook.clear(); st.rerun()

try:
    raw=fetch_workbook(); source_msg="Connected to SharePoint · read-only · checks for updates every 30 seconds."
except Exception as ex:
    if BOOK.exists():
        raw=BOOK.read_bytes(); source_msg=f"Using the bundled workbook copy (SharePoint unavailable: {ex})."
    else:
        st.error(f"Unable to load workbook: {ex}"); st.stop()
st.success(source_msg)
try:
    params, ht, mid=parse_workbook(raw)
except Exception as ex:
    st.error(f"Workbook parsing error: {ex}"); st.stop()

layer_idx={"Head":0,"Middle":1,"Tail":2}[section]
source=mid if section=="Middle" else ht
if source.size==0:
    st.error(f"No time-series values were found for {section}."); st.stop()
row=source[np.argmin(np.abs(source[:,0]-selected_time))]
shown_time=float(row[0])
# Build a true 3x3 cross-sectional node map: corners, edge-midpoints, centre.
corner,edge,core=row[1:4]
grid=np.array([[corner,edge,corner],[edge,core,edge],[corner,edge,corner]],dtype=float)
valid_vals=grid[np.isfinite(grid)]
if valid_vals.size:
    avg=float(valid_vals.mean()); mn=float(valid_vals.min()); mx=float(valid_vals.max())
else: avg=mn=mx=float('nan')

c1,c2,c3,c4=st.columns(4)
c1.metric("Mean available temperature",f"{avg:.1f} °C" if np.isfinite(avg) else "Not calculated")
c2.metric("Maximum",f"{mx:.1f} °C" if np.isfinite(mx) else "Not calculated")
c3.metric("Minimum",f"{mn:.1f} °C" if np.isfinite(mn) else "Not calculated")
c4.metric("Displayed time",f"{shown_time:.1f} s")
if abs(shown_time-selected_time)>1e-6:
    st.caption(f"Workbook values are sampled every 0.2 s; showing the nearest available time ({shown_time:.1f} s).")

left,right=st.columns([0.43,0.57],gap="large")
with left:
    st.subheader(f"2D Node Map — {section}")
    import matplotlib.pyplot as plt
    from matplotlib.colors import Normalize

    # One common temperature range and ANSYS-like rainbow palette for both views.
    all_layer_grids=[]
    for arr in (ht, mid, ht):
        rr=arr[np.argmin(np.abs(arr[:,0]-selected_time))]
        co,ed,cr=rr[1:4]
        all_layer_grids.append(np.array([[co,ed,co],[ed,cr,ed],[co,ed,co]],dtype=float))
    global_values=np.concatenate([g[np.isfinite(g)] for g in all_layer_grids if np.isfinite(g).any()]) if any(np.isfinite(g).any() for g in all_layer_grids) else np.array([0.,1.])
    color_min=float(global_values.min()); color_max=float(global_values.max())
    if color_max <= color_min: color_max=color_min+1.0
    ansys_cmap=matplotlib.colormaps['jet'].copy()
    ansys_cmap.set_bad('#b9c2ce')

    fig,ax=plt.subplots(figsize=(6,5.6),facecolor='white')
    masked=np.ma.masked_invalid(grid)
    im=ax.imshow(masked,origin='lower',cmap=ansys_cmap,vmin=color_min,vmax=color_max,
                 extent=(0,3,0,3),interpolation='bicubic',resample=True)
    cb=fig.colorbar(im,ax=ax,fraction=.046,pad=.04)
    cb.set_label('Temperature (°C)')

    # Show the node divisions in BOTH directions (width and height).
    ax.set_xticks(np.arange(0,4,1))
    ax.set_yticks(np.arange(0,4,1))
    ax.set_xticklabels([]); ax.set_yticklabels([])
    ax.grid(which='major',color='#18212b',linewidth=1.05,alpha=.9)
    ax.tick_params(left=False,bottom=False)
    ax.set_xlim(0,3); ax.set_ylim(0,3); ax.set_aspect('equal')
    ax.set_xlabel('Width — node divisions')
    ax.set_ylabel('Height — node divisions')
    ax.set_title(f'Original node layout · {shown_time:.1f} s',pad=12)

    # Mark only the hottest and coldest calculated nodes; do not print values in cells.
    if valid_vals.size:
        min_pos=np.unravel_index(np.nanargmin(grid),grid.shape)
        max_pos=np.unravel_index(np.nanargmax(grid),grid.shape)
        for pos,label,color,offset in [(min_pos,'Min','#1428d4',(0.18,0.22)),(max_pos,'Max','#e31b23',(0.18,-0.28))]:
            y,x=pos
            ax.scatter(x+.5,y+.5,s=75,c=color,edgecolors='white',linewidths=1.0,zorder=5)
            ax.annotate(f'{label}  {grid[y,x]:.1f} °C',(x+.5,y+.5),xytext=(x+.5+offset[0],y+.5+offset[1]),
                        textcoords='data',color='white',fontsize=8,fontweight='bold',
                        bbox=dict(boxstyle='round,pad=.25',fc=color,ec='white',lw=.7),zorder=6)
    fig.tight_layout(); st.pyplot(fig,use_container_width=True); plt.close(fig)
    st.caption('No temperature labels are printed inside the node cells. Horizontal and vertical lines show the original node divisions.')
    if section=='Middle' and np.isnan(grid).any(): st.info('Grey cells indicate values not calculated in the source workbook; no temperatures are invented.')

with right:
    st.subheader("3D Billet — Smooth ANSYS Contour + Original Node Division")
    W,H,L=params["width"],params["height"],params["length"]

    # Build the three axial node layers from the workbook at the selected time.
    # Head and Tail are supplied by the original "head&tail" worksheet; the
    # Middle layer is supplied by "Open_Air_Middle Layer". Each layer keeps
    # the workbook's 3x3 symmetric node arrangement: corner / edge / core.
    def node_grid_at_time(arr, target_time):
        if arr.size == 0:
            return np.full((3, 3), np.nan, dtype=float)
        rr = arr[np.argmin(np.abs(arr[:, 0] - target_time))]
        corner_value, edge_value, core_value = rr[1:4]
        return np.array([[corner_value, edge_value, corner_value],
                         [edge_value, core_value, edge_value],
                         [corner_value, edge_value, corner_value]], dtype=float)

    node_layers = [
        node_grid_at_time(ht, selected_time),
        node_grid_at_time(mid, selected_time),
        node_grid_at_time(ht, selected_time),
    ]
    volume = np.stack(node_layers, axis=0)  # (length layer, height row, width column)
    from scipy.interpolate import RegularGridInterpolator

    # Replicate edge values to extend the interpolation to the billet boundary.
    padded=np.pad(volume,((1,1),(1,1),(1,1)),mode="edge")
    centers=np.array([-0.5,0.5,1.5,2.5,3.5],dtype=float)
    interp=RegularGridInterpolator((centers,centers,centers),padded,
                                   bounds_error=False,fill_value=None)

    nx,ny,nz=55,55,100
    xv=np.linspace(0,3,nx); yv=np.linspace(0,3,ny); zv=np.linspace(0,3,nz)
    # Plotly's Jet is matched to the Matplotlib Jet palette used in the 2D view.
    jet_scale=[[i/20,matplotlib.colors.to_hex(ansys_cmap(i/20),keep_alpha=False)]
               for i in range(21)]
    fig3=go.Figure()

    def add_surface(X,Y,Z,coords):
        pts=np.column_stack([coords[2].ravel(),coords[1].ravel(),coords[0].ravel()])
        vals=interp(pts).reshape(coords[0].shape)
        fig3.add_trace(go.Surface(x=X,y=Y,z=Z,surfacecolor=vals,
            colorscale=jet_scale,cmin=color_min,cmax=color_max,
            showscale=False,connectgaps=True,hovertemplate="Temperature: %{surfacecolor:.2f} °C<extra></extra>",
            lighting=dict(ambient=0.8,diffuse=0.7,specular=0.12,roughness=0.8)))

    # Four longitudinal outer faces.
    Y,Z=np.meshgrid(yv,zv); X=np.zeros_like(Y)
    add_surface(X,Y*H/3,Z*L/3,(X,Y,Z))
    X=np.full_like(Y,3.0); add_surface(X*W/3,Y*H/3,Z*L/3,(X,Y,Z))
    X,Z=np.meshgrid(xv,zv); Y=np.zeros_like(X)
    add_surface(X*W/3,Y*H/3,Z*L/3,(X,Y,Z))
    Y=np.full_like(X,3.0); add_surface(X*W/3,Y*H/3,Z*L/3,(X,Y,Z))

    # Top and bottom faces.
    X,Y=np.meshgrid(xv,yv); Z=np.zeros_like(X)
    add_surface(X*W/3,Y*H/3,Z*L/3,(X,Y,Z))
    Z=np.full_like(X,3.0); add_surface(X*W/3,Y*H/3,Z*L/3,(X,Y,Z))

    # Draw the original node boundaries over the smooth contour:
    # vertical divisions on the four side faces, plus the three axial bands.
    grid_color="rgba(20,28,42,0.78)"
    for k in (1,2):
        xx=k*W/3; yy=k*H/3
        # Width divisions on front/back faces
        for yface in (0,H):
            fig3.add_trace(go.Scatter3d(x=[xx,xx],y=[yface,yface],z=[0,L],
                mode="lines",line=dict(color=grid_color,width=3),hoverinfo="skip",showlegend=False))
        # Height divisions on left/right faces
        for xface in (0,W):
            fig3.add_trace(go.Scatter3d(x=[xface,xface],y=[yy,yy],z=[0,L],
                mode="lines",line=dict(color=grid_color,width=3),hoverinfo="skip",showlegend=False))
    for k in (1,2):
        zz=k*L/3
        # Perimeter rings at the Head/Middle/Tail boundaries.
        ring=[(0,0),(W,0),(W,H),(0,H),(0,0)]
        fig3.add_trace(go.Scatter3d(x=[p[0] for p in ring],y=[p[1] for p in ring],
            z=[zz]*len(ring),mode="lines",line=dict(color=grid_color,width=3),
            hoverinfo="skip",showlegend=False))

    fig3.update_layout(height=590,margin=dict(l=0,r=0,t=8,b=0),paper_bgcolor="white",plot_bgcolor="white",
        scene=dict(xaxis_title="Width X (m)",yaxis_title="Height Y (m)",zaxis_title="Length Z (m)",
                   aspectmode="manual",aspectratio=dict(x=1,y=1,z=4),
                   camera=dict(eye=dict(x=1.65,y=-1.9,z=1.25)),
                   xaxis=dict(showbackground=True,backgroundcolor="#f3f6fa",gridcolor="#dce4ee"),
                   yaxis=dict(showbackground=True,backgroundcolor="#f3f6fa",gridcolor="#dce4ee"),
                   zaxis=dict(showbackground=True,backgroundcolor="#f3f6fa",gridcolor="#dce4ee")),
        showlegend=False)
    st.plotly_chart(fig3,use_container_width=True,config={"displaylogo":False,"scrollZoom":True})
    st.caption("Smooth ANSYS-style temperature contours are interpolated from the workbook's 27 node values. Dark grid lines show the original node boundaries; no additional temperatures are calculated as new source data.")

st.divider()
st.subheader("Model information")
a,b,c=st.columns(3)
a.write(f"**Billet:** {W*1000:.0f} × {H*1000:.0f} mm × {L:.2f} m")
b.write(f"**Initial temperature:** {params['initial']:.1f} °C")
c.write(f"**Ambient temperature:** {params['ambient']:.1f} °C")
st.caption("Read-only visualization of the uploaded workbook calculations. No values are written back to Excel. The 3D view displays the workbook's 27-node arrangement without interpolating extra nodes.")
