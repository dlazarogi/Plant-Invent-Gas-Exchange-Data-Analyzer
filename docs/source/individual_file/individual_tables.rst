.. _individual_tables-label:

Raw data and Interactive Calculated Data
========================================

Generally, you will want to take a look to the original data in order to evaluate the data retrieval was correctly and the calculations are aligned with their raw data.

The main window displays several tabs, with their corresponding subtabs, arranging the content in the ideal evaluation and analysis process.

Raw data tab
^^^^^^^^^^^^

The Raw data tab can be used to check that the original information was correctly inputed in the system.

.. figure:: ind_file_raw_data_table.png
    :align: center
    :width: 80%

    Raw Data tab 

    
No further action is executed in this tab, but it is important to keep it to allow a visual inspection on the original information. You can use the horizontal and vertical scroll bars to navigate along the data frame.

Interactive Calculated Data tab
^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^

The information displayed in the data frame allows to inspect the fields current and/or active with their corresponding calculations.

This is particularly important because here we can proceed with important improvements for data display and exportation.


.. figure:: ind_file_interactive_calculated_data_table.png
  :align: center

  Interactive Calculated Data tab

In this tab the user can modify initially important parameters that could not be recorded properly during the data recording phase.

By default, it is expected to be able to modify four fields:

   * Leaf Area
   * Air flow rate
   * Absorbed Radiation
   * Boundary Layer Conductance
   * Cuticular conductance

The recommendation is to fill one parameter at a time and press the corresponding button. Empty boxes will not modify the original data to the interactive calculated data.

GEDA also allows to update the channel name. You can incorporate the values to each box. It is recommended to execute this change as the last modification (not mandatory). The modifications will be displayed also in the **Processing Controls** area and the **Time Range Information** area in the side pannel as well as in the plots (``Interactive plots`` tab).

The ``Download Data`` button will allow you to choose if you want export the data in two different ways:

 * RE-IMPORT (usually focused for batch analysis). It will export the 28 columns with the updates for the channels selected in the side panel.
 * ALL-COLUMNS. It will export all the calculated columns for the channels selected in the side panel.
