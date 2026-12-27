.. _individual_plots-label:

Interactive Plots tab
=====================

Despite scientifically the first thing is to proceed with an Exploratory Data Analysis (EDA), the urgency to have a first check about the results makes users to skip this step.

You can use the Interactive Plots tab to visualize the data and identify any potential issues or patterns.

Here you will have different tabs with multiple plots.

Environment tab
^^^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

   * Air Temperature. Values from the sensor
   * Saturation Humidity at Air Temperature

   .. math::
      \text{saturating air humidity} = 6.04 \times
      e^{\left(17.569 \text{ x air temp} / (241.9 \text{ + air temp})\right)}

   * Absorbed Radiation. Values from the input file or after updating values.
   * Relative Air Humidity

   .. math::
      \text{relative air humidity} = (H2O\_M / \text{saturating air humidity}) * 100

   * Vapour Pressure Deficit (VPD). Calculated as:

   .. math::
      \text{saturating air humidity} * (1 - \text{relative chamber air humidity}) / 10
   
   * Radiation-Induced Leaf Temperature Increase

   .. math::
      \text{Radiation-Induced Leaf Temperature Increase} = \text{absorbed radiation} / 0.00137
   
   
   0.00137 is an empirical heat-dissipation coefficient derived from the leaf energy balance equation.

Base Fluxes tab
^^^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

Photosynthesis tab
^^^^^^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

Humidity/Vapor tab
^^^^^^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

Conductances tab
^^^^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

Ozone tab
^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

CO2 tab
^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

Mesophyll tab
^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

Biochemistry tab
^^^^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

Efficiency tab
^^^^^^^^^^^^^^

The graphical infromation in separate plots downloadable individually include the following outputs:

