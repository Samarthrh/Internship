import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import numpy as np

def create_flowchart():
    fig, ax = plt.subplots(figsize=(12, 16))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 16)
    ax.axis('off')
    
    # Define box style
    box_style = dict(boxstyle="round,pad=0.3", facecolor="lightblue", edgecolor="black", linewidth=2)
    box_style_start = dict(boxstyle="round,pad=0.3", facecolor="lightgreen", edgecolor="black", linewidth=2)
    box_style_end = dict(boxstyle="round,pad=0.3", facecolor="lightcoral", edgecolor="black", linewidth=2)
    box_style_decision = dict(boxstyle="round,pad=0.3", facecolor="lightyellow", edgecolor="black", linewidth=2)
    
    # Title
    ax.text(5, 15.5, "PhotoNest - User Navigation Flow", 
            fontsize=16, fontweight='bold', ha='center', va='center')
    ax.text(5, 15.0, "Photographer Booking Website", 
            fontsize=12, ha='center', va='center', style='italic')
    
    # Define positions (x, y)
    positions = {
        'start': (5, 14.0),
        'homepage': (5, 12.5),
        'search': (5, 11.0),
        'categories': (2, 9.5),
        'shop': (5, 9.5),
        'filters': (5, 8.0),
        'view_package': (5, 6.5),
        'book': (5, 5.0),
        'contact': (8, 11.0),
        'how_it_works': (8, 9.5),
        'confirmation': (5, 3.5),
        'end': (5, 2.0)
    }
    
    # Draw boxes
    # Start
    ax.text(positions['start'][0], positions['start'][1], "START", 
            fontsize=12, fontweight='bold', ha='center', va='center',
            bbox=box_style_start)
    
    # Homepage
    ax.text(positions['homepage'][0], positions['homepage'][1], 
            "Homepage\nLanding Page", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # Decision: Search or Browse
    ax.text(positions['search'][0], positions['search'][1], 
            "Search or Browse?", 
            fontsize=11, ha='center', va='center',
            bbox=box_style_decision)
    
    # Categories
    ax.text(positions['categories'][0], positions['categories'][1], 
            "Browse\nCategories", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # Shop Page
    ax.text(positions['shop'][0], positions['shop'][1], 
            "Shop Page\nView All Packages", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # Filters
    ax.text(positions['filters'][0], positions['filters'][1], 
            "Apply Filters\n(Category, Price, City)", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # View Package
    ax.text(positions['view_package'][0], positions['view_package'][1], 
            "View Package\nDetails", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # Book Now
    ax.text(positions['book'][0], positions['book'][1], 
            "Click 'Book Now'\nInitiate Booking", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # Contact Page (side branch)
    ax.text(positions['contact'][0], positions['contact'][1], 
            "Contact Page\nAsk Questions", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # How it Works (side branch)
    ax.text(positions['how_it_works'][0], positions['how_it_works'][1], 
            "How it Works\nLearn Process", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # Confirmation
    ax.text(positions['confirmation'][0], positions['confirmation'][1], 
            "Booking\nConfirmation", 
            fontsize=11, ha='center', va='center',
            bbox=box_style)
    
    # End
    ax.text(positions['end'][0], positions['end'][1], 
            "END", 
            fontsize=12, fontweight='bold', ha='center', va='center',
            bbox=box_style_end)
    
    # Draw arrows
    def draw_arrow(start, end, label=""):
        ax.annotate('', xy=(end[0], end[1]), xytext=(start[0], start[1]),
                   arrowprops=dict(arrowstyle='->', lw=1.5, color='black'))
        if label:
            mid_x = (start[0] + end[0]) / 2
            mid_y = (start[1] + end[1]) / 2
            ax.text(mid_x + 0.2, mid_y, label, fontsize=9, style='italic')
    
    # Main flow
    draw_arrow(positions['start'], positions['homepage'])
    draw_arrow(positions['homepage'], positions['search'])
    
    # Search path
    draw_arrow(positions['search'], positions['shop'], "Search")
    
    # Browse path
    ax.annotate('', xy=(positions['categories'][0], positions['categories'][1]), 
               xytext=(positions['search'][0] - 0.5, positions['search'][1] - 0.5),
               arrowprops=dict(arrowstyle='->', lw=1.5, color='black'))
    ax.text(3.2, 10.2, "Browse", fontsize=9, style='italic')
    
    draw_arrow(positions['categories'], positions['shop'])
    
    # Continue main flow
    draw_arrow(positions['shop'], positions['filters'])
    draw_arrow(positions['filters'], positions['view_package'])
    draw_arrow(positions['view_package'], positions['book'])
    draw_arrow(positions['book'], positions['confirmation'])
    draw_arrow(positions['confirmation'], positions['end'])
    
    # Side branches
    draw_arrow(positions['homepage'], positions['contact'], "Navigate")
    draw_arrow(positions['homepage'], positions['how_it_works'], "Navigate")
    
    # Add return arrows (optional)
    ax.annotate('', xy=(positions['homepage'][0], positions['homepage'][1] + 0.3), 
               xytext=(positions['contact'][0], positions['contact'][1] + 0.3),
               arrowprops=dict(arrowstyle='->', lw=1.5, color='gray', linestyle='dashed'))
    ax.text(6.8, 11.8, "Return", fontsize=8, style='italic', color='gray')
    
    # Add legend
    legend_elements = [
        patches.Patch(facecolor='lightgreen', edgecolor='black', label='Start/End'),
        patches.Patch(facecolor='lightblue', edgecolor='black', label='Process'),
        patches.Patch(facecolor='lightyellow', edgecolor='black', label='Decision'),
    ]
    ax.legend(handles=legend_elements, loc='upper left', bbox_to_anchor=(0.01, 0.99), 
              fontsize=9, frameon=True, facecolor='white', edgecolor='black')
    
    plt.tight_layout()
    plt.savefig('PhotoNest_Flowchart.png', dpi=300, bbox_inches='tight', facecolor='white')
    plt.show()
    print("Flowchart saved as 'PhotoNest_Flowchart.png'")

if __name__ == "__main__":
    create_flowchart()